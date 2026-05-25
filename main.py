"""
MedSort - מערכת אוטומטית למילוי טבלת סיכום מסמכים רפואיים
עבור חוות דעת אורתופדית של ד"ר אמיר רובין מול ביטוח לאומי.

מאפיינים מובנים:
- Source citation חובה לכל שורה (מסמך + עמוד)
- Validation Pass שני - Claude בודק את עצמו
- זיהוי מסמכים כפולים (MD5 hash)
- זיהוי מסמכים לא קריאים
- ציון ביטחון לכל שורה (1-5)
- חוקי אנטי-הזיות קשיחים

Usage:
    python main.py "פגיעה אורתופדית בברכיים מתאונת דרכים 04/2024" doc1.pdf doc2.pdf ...
"""

import base64
import hashlib
import json
import os
import sys
from pathlib import Path

from anthropic import Anthropic
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

MODEL = "claude-3-5-sonnet-20241022"
MAX_TOKENS = 8000
ENABLE_VALIDATION_PASS = True  # Second Claude call to verify the first

SCRIPT_DIR = Path(__file__).parent
PROMPT_PATH = SCRIPT_DIR / "master_prompt.md"


# ---------- Duplicate detection ----------

def detect_duplicate_files(file_paths: list[Path]) -> dict[str, list[str]]:
    """Group files by MD5 hash. Returns {hash: [filenames]} for groups with >1 file."""
    hash_map: dict[str, list[str]] = {}
    for p in file_paths:
        h = hashlib.md5(p.read_bytes()).hexdigest()
        hash_map.setdefault(h, []).append(p.name)
    return {h: names for h, names in hash_map.items() if len(names) > 1}


# ---------- Claude integration ----------

def load_prompt(injury_context: str) -> str:
    template = PROMPT_PATH.read_text(encoding="utf-8")
    return template.replace("[INJURY_CONTEXT]", injury_context)


def encode_file_for_claude(path: Path) -> dict:
    ext = path.suffix.lower()
    data = base64.standard_b64encode(path.read_bytes()).decode("utf-8")

    if ext == ".pdf":
        return {
            "type": "document",
            "source": {
                "type": "base64",
                "media_type": "application/pdf",
                "data": data,
            },
        }

    media_type_map = {
        ".jpg": "image/jpeg",
        ".jpeg": "image/jpeg",
        ".png": "image/png",
        ".webp": "image/webp",
        ".gif": "image/gif",
    }
    if ext not in media_type_map:
        raise ValueError(f"Unsupported file type: {ext}")

    return {
        "type": "image",
        "source": {
            "type": "base64",
            "media_type": media_type_map[ext],
            "data": data,
        },
    }


def parse_claude_json(text: str) -> dict:
    """Strip code fences and parse JSON from Claude's response."""
    if "```json" in text:
        text = text.split("```json", 1)[1].split("```", 1)[0]
    elif "```" in text:
        text = text.split("```", 1)[1].split("```", 1)[0]
    start = text.find("{")
    end = text.rfind("}") + 1
    if start < 0 or end <= start:
        raise ValueError(f"Could not find JSON in Claude response:\n{text[:500]}")
    return json.loads(text[start:end])


def build_files_block(file_paths: list[Path]) -> tuple[list[dict], str]:
    """Return Claude content blocks + a list of filenames for validation."""
    content: list[dict] = []
    filenames: list[str] = []
    for fp in file_paths:
        # Tag each file with its name so Claude knows which file it's reading
        content.append({"type": "text", "text": f"=== מסמך: {fp.name} ==="})
        content.append(encode_file_for_claude(fp))
        filenames.append(fp.name)
    return content, filenames


def extract_pass(injury_context: str, file_paths: list[Path]) -> dict:
    """First Claude call - extract structured data from all documents."""
    client = Anthropic()
    prompt = load_prompt(injury_context)

    file_blocks, filenames = build_files_block(file_paths)
    filenames_str = "\n".join(f"- {n}" for n in filenames)
    extra_context = (
        f"\n\n--- רשימת הקבצים שאתה רואה: ---\n{filenames_str}\n\n"
        "השתמש בשם הקובץ המדויק (כפי שמופיע ברשימה) בשדה source_document.\n"
    )

    content = [{"type": "text", "text": prompt + extra_context}] + file_blocks

    response = client.messages.create(
        model=MODEL,
        max_tokens=MAX_TOKENS,
        messages=[{"role": "user", "content": content}],
    )

    return parse_claude_json(response.content[0].text)


VERIFICATION_PROMPT = """אתה מבצע ביקורת איכות (QA) לטבלת סיכום שמודל אחר ייצר מתוך מסמכים רפואיים.

המשימה: עבור כל שורה בטבלה - ודא שהיא ניתנת לאיתור באמת באחד מהמסמכים. אם שורה מכילה ערך שלא קיים במסמכים → סמן אותה כ-`unverified`.

חוקי בדיקה:
1. **שם הקובץ ב-`source_document`** חייב להיות אחד מהקבצים שצורפו.
2. **התאריך והגורם** חייבים להופיע במסמך הנטען (לא משוערים).
3. **תוכן השורה** חייב להתבסס על טקסט במסמך - לא פרשנות, לא ניחושים.
4. אם זיהית **שורה חסרה** (אירוע משמעותי שמופיע במסמכים אך לא בטבלה) - הוסף לרשימת `missing_rows`.

החזר JSON בלבד:
```json
{
  "verified_row_indexes": [0, 1, 2, ...],
  "unverified_row_indexes": [4, ...],
  "unverified_reasons": {"4": "התאריך 12/05/2024 לא מופיע באף מסמך"},
  "missing_rows": ["תיאור קצר של אירוע משמעותי שחסר בטבלה"]
}
```

הטבלה שעליך לבדוק:
"""


def validation_pass(injury_context: str, file_paths: list[Path], extracted: dict) -> dict:
    """Second Claude call - verify each row exists in source documents."""
    client = Anthropic()

    file_blocks, _ = build_files_block(file_paths)
    table_json = json.dumps({"rows": extracted.get("rows", [])}, ensure_ascii=False, indent=2)

    full_prompt = (
        VERIFICATION_PROMPT
        + "\n\n"
        + table_json
        + f"\n\nהקשר התיק: {injury_context}\n"
    )

    content = [{"type": "text", "text": full_prompt}] + file_blocks

    response = client.messages.create(
        model=MODEL,
        max_tokens=2000,
        messages=[{"role": "user", "content": content}],
    )

    return parse_claude_json(response.content[0].text)


def apply_validation(extracted: dict, validation: dict) -> dict:
    """Merge validation results into the extracted data."""
    rows = extracted.get("rows", [])
    unverified = set(validation.get("unverified_row_indexes", []))
    reasons = validation.get("unverified_reasons", {}) or {}

    for idx, row in enumerate(rows):
        if idx in unverified:
            row["verification_status"] = "unverified"
            row["verification_reason"] = reasons.get(str(idx), "לא אומת בעיבוד שני")
            # Drop confidence if it's high but row failed verification
            if row.get("confidence", 5) >= 4:
                row["confidence"] = 2
        else:
            row["verification_status"] = "verified"

    # Add alerts for missing rows
    alerts = extracted.setdefault("alerts", [])
    for missing in validation.get("missing_rows", []) or []:
        alerts.append({
            "type": "missing_row",
            "severity": "warning",
            "message": f"ייתכן שחסרה שורה: {missing}",
        })

    return extracted


def process_case(injury_context: str, file_paths: list[Path]) -> dict:
    """Full pipeline: dedupe → extract → validate."""
    # Step 1: file-level deduplication (exact byte-identical)
    duplicates = detect_duplicate_files(file_paths)
    deduped_paths: list[Path] = []
    seen_hashes: set[str] = set()
    for p in file_paths:
        h = hashlib.md5(p.read_bytes()).hexdigest()
        if h not in seen_hashes:
            deduped_paths.append(p)
            seen_hashes.add(h)

    # Step 2: extraction
    data = extract_pass(injury_context, deduped_paths)

    # Step 3: register file-level duplicates as alerts
    alerts = data.setdefault("alerts", [])
    for h, names in duplicates.items():
        alerts.append({
            "type": "duplicate",
            "severity": "warning",
            "message": f"קבצים זהים זוהו וטופלו פעם אחת בלבד: {', '.join(names)}",
        })

    # Step 4: validation pass
    if ENABLE_VALIDATION_PASS:
        try:
            validation = validation_pass(injury_context, deduped_paths, data)
            data = apply_validation(data, validation)
        except Exception as e:
            data.setdefault("alerts", []).append({
                "type": "validation_failed",
                "severity": "warning",
                "message": f"ביקורת אוטומטית נכשלה - מומלצת ביקורת ידנית: {e}",
            })

    return data


# ---------- Word document generation ----------

def set_rtl_paragraph(paragraph):
    pPr = paragraph._p.get_or_add_pPr()
    bidi = OxmlElement("w:bidi")
    pPr.append(bidi)
    paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT


def set_rtl_cell(cell):
    tcPr = cell._tc.get_or_add_tcPr()
    bidi = OxmlElement("w:bidi")
    tcPr.append(bidi)
    for p in cell.paragraphs:
        set_rtl_paragraph(p)


def set_rtl_section(section):
    sectPr = section._sectPr
    bidi = OxmlElement("w:bidi")
    sectPr.append(bidi)


def set_table_rtl(table):
    tblPr = table._tbl.tblPr
    bidi = OxmlElement("w:bidiVisual")
    tblPr.append(bidi)


def style_run(run, *, bold=False, italic=False, size=11, color=None, name="David"):
    run.font.name = name
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    if color:
        run.font.color.rgb = color
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:cs"), name)


def shade_cell(cell, color_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), color_hex)
    tcPr.append(shd)


def write_content_cell(cell, row: dict):
    """Write content + small italic source citation + confidence marker."""
    cell.text = ""  # clear default paragraph
    p = cell.paragraphs[0]
    set_rtl_paragraph(p)

    # Main content
    run = p.add_run(row.get("content", ""))
    style_run(run, size=11)

    # Source citation - smaller italic grey
    src_doc = row.get("source_document", "")
    src_page = row.get("source_page", "")
    if src_doc:
        src_text = f"  [{src_doc}"
        if src_page:
            src_text += f", עמ' {src_page}"
        src_text += "]"
        src_run = p.add_run(src_text)
        style_run(
            src_run,
            italic=True,
            size=8,
            color=RGBColor(0x80, 0x80, 0x80),
        )

    # Confidence marker for low-confidence rows
    conf = row.get("confidence", 5)
    status = row.get("verification_status", "verified")
    if status == "unverified":
        warn = p.add_run("  ⚠ לא אומת")
        style_run(warn, italic=True, size=9, color=RGBColor(0xC0, 0x00, 0x00))
    elif conf <= 2:
        warn = p.add_run(f"  ⚠ ביטחון נמוך ({conf}/5)")
        style_run(warn, italic=True, size=9, color=RGBColor(0xD9, 0x73, 0x06))


def build_docx(data: dict, output_path):
    doc = Document()

    for section in doc.sections:
        set_rtl_section(section)
        section.left_margin = Cm(2)
        section.right_margin = Cm(2)
        section.top_margin = Cm(2)
        section.bottom_margin = Cm(2)

    # Title
    title = doc.add_paragraph()
    set_rtl_paragraph(title)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run("טבלת סיכום מסמכים רפואיים")
    style_run(run, bold=True, size=14)

    doc.add_paragraph()

    # Main table
    table = doc.add_table(rows=1, cols=3)
    table.style = "Table Grid"
    set_table_rtl(table)

    # Header row
    headers = ["תאריך", "גורם", "תוכן"]
    for i, header in enumerate(headers):
        cell = table.rows[0].cells[i]
        cell.text = ""
        p = cell.paragraphs[0]
        set_rtl_paragraph(p)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(header)
        style_run(run, bold=True, size=12)
        shade_cell(cell, "D9E2F3")

    # Data rows
    rows = data.get("rows", [])
    for row_data in rows:
        row = table.add_row()

        # Date cell
        row.cells[0].text = row_data.get("date", "")
        set_rtl_cell(row.cells[0])
        for p in row.cells[0].paragraphs:
            for r in p.runs:
                style_run(r, size=11)

        # Source cell
        row.cells[1].text = row_data.get("source", "")
        set_rtl_cell(row.cells[1])
        for p in row.cells[1].paragraphs:
            for r in p.runs:
                style_run(r, size=11)

        # Content cell - with citation + confidence marker
        write_content_cell(row.cells[2], row_data)

    # Column widths
    widths = [Cm(2.5), Cm(3.5), Cm(11.0)]
    for col, width in zip(table.columns, widths):
        for cell in col.cells:
            cell.width = width

    # Alerts section
    alerts = data.get("alerts", [])
    if alerts:
        doc.add_paragraph()
        p = doc.add_paragraph()
        set_rtl_paragraph(p)
        run = p.add_run("⚠️ התראות מערכת")
        style_run(run, bold=True, size=12, color=RGBColor(0xC0, 0x00, 0x00))

        for alert in alerts:
            ap = doc.add_paragraph()
            set_rtl_paragraph(ap)
            severity = alert.get("severity", "warning")
            prefix = "🔴 " if severity == "critical" else "🟡 "
            run = ap.add_run(prefix + alert.get("message", ""))
            style_run(run, size=10)

    # Skipped documents section
    skipped = data.get("skipped_documents", [])
    if skipped:
        doc.add_paragraph()
        p = doc.add_paragraph()
        set_rtl_paragraph(p)
        run = p.add_run("📄 מסמכים שלא עובדו")
        style_run(run, bold=True, size=12)

        for s in skipped:
            sp = doc.add_paragraph()
            set_rtl_paragraph(sp)
            run = sp.add_run(f"• {s.get('filename', '')} - {s.get('reason', '')}")
            style_run(run, size=10, color=RGBColor(0x60, 0x60, 0x60))

    # Footer note
    doc.add_paragraph()
    note = doc.add_paragraph()
    set_rtl_paragraph(note)
    run = note.add_run(
        "הערה: כל שורה מקושרת למסמך המקור [בסוגריים מרובעים]. "
        "שורות עם ⚠ דורשות ביקורת ידנית של הרופא לפני שימוש בחוות הדעת."
    )
    style_run(run, italic=True, size=9, color=RGBColor(0x80, 0x80, 0x80))

    doc.save(output_path)


# ---------- CLI ----------

def main():
    if len(sys.argv) < 3:
        print("שימוש: python main.py 'הקשר התיק' file1.pdf [file2.pdf ...]")
        sys.exit(1)

    injury_context = sys.argv[1]
    file_paths = [Path(p) for p in sys.argv[2:]]

    if not os.environ.get("ANTHROPIC_API_KEY"):
        print("שגיאה: משתנה ANTHROPIC_API_KEY לא הוגדר")
        sys.exit(1)

    missing = [p for p in file_paths if not p.exists()]
    if missing:
        print(f"קבצים שלא נמצאו: {missing}")
        sys.exit(1)

    print(f"📄 שלב 1/2: חילוץ מ-{len(file_paths)} קבצים...")
    data = process_case(injury_context, file_paths)

    rows = data.get("rows", [])
    alerts = data.get("alerts", [])
    skipped = data.get("skipped_documents", [])
    unverified = sum(
        1 for r in rows if r.get("verification_status") == "unverified"
    )
    low_conf = sum(1 for r in rows if r.get("confidence", 5) <= 2)

    print(f"✓ {len(rows)} שורות · {unverified} לא אומתו · {low_conf} ביטחון נמוך")
    print(f"✓ {len(alerts)} התראות · {len(skipped)} מסמכים דולגו")

    output_path = Path("output.docx")
    build_docx(data, output_path)
    print(f"✓ נשמר: {output_path.resolve()}")


if __name__ == "__main__":
    main()
