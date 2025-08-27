# fill_motion.py
# Run (VS Code terminal):
#   py -m pip install docxtpl jinja2 python-dateutil pywin32
#   py fill_motion.py
#
# Template placeholders SUPPORTED in your DOCX:
#   {{ CourtDistrict }}
#   {{ CourtDivision }}
#   {{ CourtType }}               # (kept for backward compatibility)
#   {{ MotionCalendarDate }}
#   {{ PetitionDate }}
#   {{ PetitionDatePlus30 }}
#   {{ DebtorName }}
#   {{ DismissedCaseNumber }}
#   {{ DismissalDate }}
#   {{ CaseNumber }}
#   {{ DismissalReason }}
#   {{ ChangeInCircum }}
#   {{ ChapterNumber }}
#   {{ DocketEntryNo }}
#   {{ TrusteesReason }}

from pathlib import Path
from zipfile import ZipFile
import json, subprocess, shutil, sys, re
from datetime import date, timedelta
from dateutil.parser import parse
from docxtpl import DocxTemplate

BASE_DIR = Path(__file__).parent.resolve()
DATAFILE = BASE_DIR / "data" / "payload.json"
OUT_DIR  = BASE_DIR / "out"

# Your template(s). .doc files will be auto-converted to .docx via Word COM if available.
TEMPLATE_CANDIDATES = [
    BASE_DIR / "templates" / "Motion to Extend Fillable.docx",
    BASE_DIR / "templates" / "Motion_to_Extend_Fillable.docx",
    BASE_DIR / "templates" / "Motion to Ex. Stay Temp.docx",
    BASE_DIR / "templates" / "Motion_to_Ex_Stay_Temp.docx",
    BASE_DIR / "templates" / "Motion to Extend Fillable.doc",
    BASE_DIR / "templates" / "Motion_to_Extend_Fillable.doc",
    BASE_DIR / "templates" / "Motion to Ex. Stay Temp.doc",
    BASE_DIR / "templates" / "Motion_to_Ex_Stay_Temp.doc",
]

OUTPUT_BASENAME = "Motion_to_Extend_Fillable_FILLED"

EXPECTED_KEYS = [
    "CourtDistrict",
    "CourtDivision",
    "CourtType",
    "MotionCalendarDate",
    "PetitionDate",
    "PetitionDatePlus30",
    "DebtorName",
    "DismissedCaseNumber",
    "DismissalDate",
    "CaseNumber",
    "DismissalReason",
    "ChangeInCircum",
    "ChapterNumber",
    "DocketEntryNo",
    "TrusteesReason",
]

# ---------- helpers ----------

def load_payload() -> dict:
    if not DATAFILE.exists():
        raise SystemExit(f"Data file not found: {DATAFILE}")
    try:
        return json.loads(DATAFILE.read_text(encoding="utf-8"))
    except Exception as e:
        raise SystemExit(f"Failed to read JSON at {DATAFILE}: {e}")

def parse_date(dt_like) -> date | None:
    if not dt_like:
        return None
    try:
        return parse(str(dt_like)).date()
    except Exception:
        return None

def fmt_long(dt_like) -> str:
    if not dt_like:
        return ""
    try:
        d = dt_like if isinstance(dt_like, date) else parse(str(dt_like)).date()
        return f"{d.strftime('%B')} {d.day}, {d.year}"
    except Exception:
        return ""

def ensure_docx_template() -> Path:
    """Find template; if it's .doc, try to convert to .docx via Word COM."""
    for p in TEMPLATE_CANDIDATES:
        if p.exists():
            if p.suffix.lower() == ".docx":
                return p
            docx_out = p.with_suffix(".docx")
            if convert_doc_to_docx(p, docx_out) and docx_out.exists():
                return docx_out
            raise SystemExit(
                f"Template is .doc and automatic conversion failed.\n"
                f"Open in Word and Save As .docx, then re-run.\nProblem file: {p}"
            )
    raise SystemExit("Template not found. Tried:\n  " + "\n  ".join(str(x) for x in TEMPLATE_CANDIDATES))

def convert_doc_to_docx(doc_path: Path, out_path: Path) -> bool:
    try:
        import win32com.client as win32
    except Exception:
        return False
    try:
        word = win32.gencache.EnsureDispatch("Word.Application")
        word.Visible = False
        doc = word.Documents.Open(str(doc_path.resolve()))
        # wdFormatXMLDocument = 12
        doc.SaveAs(str(out_path.resolve()), FileFormat=12)
        doc.Close(False)
        word.Quit()
        return True
    except Exception:
        try:
            word.Quit()
        except Exception:
            pass
        return False

def convert_to_pdf_wordcom(docx_path: Path) -> Path | None:
    try:
        import win32com.client as win32
    except Exception:
        return None
    pdf_path = docx_path.with_suffix(".pdf")
    word = win32.gencache.EnsureDispatch("Word.Application")
    word.Visible = False
    doc = word.Documents.Open(str(docx_path.resolve()))
    # wdExportFormatPDF = 17
    doc.ExportAsFixedFormat(str(pdf_path.resolve()), 17)
    doc.Close(False)
    word.Quit()
    return pdf_path

def convert_to_pdf_libreoffice(docx_path: Path) -> Path | None:
    if not shutil.which("soffice"):
        return None
    subprocess.run([
        "soffice", "--headless", "--convert-to", "pdf",
        "--outdir", str(OUT_DIR), str(docx_path)
    ], check=True)
    return docx_path.with_suffix(".pdf")

def convert_to_pdf(docx_path: Path) -> Path:
    pdf = convert_to_pdf_wordcom(docx_path) or convert_to_pdf_libreoffice(docx_path)
    if not pdf or not pdf.exists():
        raise SystemExit(
            "Could not convert to PDF. Install MS Word + pywin32 or LibreOffice (soffice on PATH)."
        )
    return pdf

def docx_xml(path: Path) -> str:
    try:
        with ZipFile(path, "r") as z:
            return z.read("word/document.xml").decode("utf-8", errors="ignore")
    except Exception:
        return ""

def warn_unresolved_placeholders(docx_path: Path):
    """After render, warn if any '{{...}}' leftovers remain."""
    xml = docx_xml(docx_path)
    leftovers = re.findall(r"{{[^}]+}}", xml)
    if leftovers:
        print("\nWARNING: Unresolved placeholders still in output:")
        for tok in leftovers:
            print("  -", tok)
        print("Check spelling/case in the template and context keys above.\n")

# ---------- context build ----------

def _parse_district_division_from_court_type(ct: str) -> tuple[str, str]:
    """Best-effort parser for e.g. 'Southern District of Florida Fort Lauderdale Division'."""
    if not ct:
        return "", ""
    ct_u = ct.upper()
    # District like 'SOUTHERN DISTRICT OF FLORIDA'
    m_dist = re.search(r'([A-Z ]*DISTRICT OF [A-Z ]+)', ct_u)
    district = (m_dist.group(1).strip() if m_dist else "").strip()
    # Division like 'FORT LAUDERDALE' --> add ' DIVISION'
    m_div = re.search(r'([A-Z ]+?)\s+DIVISION', ct_u)
    division_core = (m_div.group(1).strip() if m_div else "")
    division = (division_core + " DIVISION").strip() if division_core else ""
    return district, division

def build_context(ai: dict) -> dict:
    # District / Division: prefer explicit fields; else try to parse from 'court_type'; else defaults.
    district = (ai.get("court_district") or "").strip()
    division = (ai.get("court_division")  or "").strip()
    if not (district and division) and ai.get("court_type"):
        d2, v2 = _parse_district_division_from_court_type(str(ai["court_type"]))
        district = district or d2
        division = division or v2
    district = (district or "SOUTHERN DISTRICT OF FLORIDA").upper()
    division = (division or "FORT LAUDERDALE DIVISION").upper()
    court_type = f"{district} {division}"  # kept for any legacy {{ CourtType }} usage

    # Debtor uppercase
    debtor = (ai.get("debtor_name") or "").upper()

    # Dates
    motion_cal      = fmt_long(ai.get("motion_calendar_date"))
    petition_dt_obj = parse_date(ai.get("petition_date"))
    petition_str    = fmt_long(petition_dt_obj)
    petition_plus30 = fmt_long(petition_dt_obj + timedelta(days=30) if petition_dt_obj else "")
    dismissal_str   = fmt_long(ai.get("dismissal_date"))

    # Flexible sources
    docket_no = (
        ai.get("docket_entry_no")
        or ai.get("docket_entry_number")
        or ai.get("docket_no")
        or ai.get("docket")
        or ""
    )
    trustees_reason = (
        ai.get("trustees_reason")
        or ai.get("trustee_reason")
        or ai.get("trustee_s_reason")
        or ai.get("trustees_reason_text")
        or ""
    )

    ctx = {
        "CourtDistrict":        district,
        "CourtDivision":        division,
        "CourtType":            court_type,
        "MotionCalendarDate":   motion_cal,
        "PetitionDate":         petition_str,
        "PetitionDatePlus30":   petition_plus30,
        "DebtorName":           debtor,
        "DismissedCaseNumber":  ai.get("dismissed_case_number") or ai.get("dismissed_case_no") or "",
        "DismissalDate":        dismissal_str,
        "CaseNumber":           ai.get("case_no") or ai.get("case_number") or "",
        "DismissalReason":      ai.get("dismissal_reason") or "",
        "ChangeInCircum":       ai.get("change_in_circum") or ai.get("change_in_circumstances") or "",
        "ChapterNumber":        str(ai.get("chapter") or ai.get("chapter_number") or "").strip(),
        "DocketEntryNo":        str(docket_no).strip(),
        "TrusteesReason":       str(trustees_reason).strip(),
    }
    return ctx

def debug_dump_context(ctx: dict):
    print("\n--- Context to render ---")
    for k in EXPECTED_KEYS:
        print(f"{k}: {ctx.get(k, '')!r}")
    print("-------------------------\n")
    empties = [k for k in EXPECTED_KEYS if not (ctx.get(k) or "").strip()]
    if empties:
        print("NOTE: These expected fields are empty based on your JSON:")
        for k in empties:
            print("  -", k)
        print("If any of these exist in the DOCX, they will render blank.\n")

# ---------- render ----------

def render_docx(template_docx: Path, ctx: dict, name_slug: str) -> Path:
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    out_docx = OUT_DIR / f"{name_slug}.docx"
    if out_docx.exists():
        out_docx.unlink()

    doc = DocxTemplate(template_docx)
    doc.render(ctx)
    doc.save(out_docx)
    warn_unresolved_placeholders(out_docx)
    return out_docx

def main():
    template = ensure_docx_template()
    ai_data  = load_payload()
    ctx      = build_context(ai_data)
    debug_dump_context(ctx)

    docx_path = render_docx(template, ctx, OUTPUT_BASENAME)
    print("DOCX:", docx_path.resolve())

    pdf_path = convert_to_pdf(docx_path)
    print("PDF: ", pdf_path.resolve())

    # Keep only PDF (delete the intermediate DOCX)
    try:
        docx_path.unlink()
        print("Deleted DOCX to keep only PDF:", docx_path.name)
    except Exception as e:
        print("NOTE: Could not delete DOCX:", e)

if __name__ == "__main__":
    try:
        main()
    except SystemExit as e:
        print(e)
        sys.exit(1)




