# fill_modify_plan.py
# Run:
#   py -m pip install docxtpl jinja2 python-dateutil python-docx
#   py fill_modify_plan.py

from __future__ import annotations
from pathlib import Path
from zipfile import ZipFile
import json, re
from datetime import date
from dateutil.parser import parse
from docxtpl import DocxTemplate

# -------------------- paths --------------------
BASE_DIR = Path(__file__).parent.resolve()
DATAFILE = BASE_DIR / "data" / "payload.modify_plan.json"  # <- change if you prefer a different path/name
OUT_DIR  = BASE_DIR / "out"

TEMPLATE_CANDIDATES = [
    BASE_DIR / "templates" / "Motion to Modify Plan (template).docx",
]

OUTPUT_BASENAME = "Motion_to_Modify_Plan_FILLED"

# -------------------- helpers --------------------
def load_payload() -> dict:
    return json.loads(DATAFILE.read_text(encoding="utf-8"))


def parse_date(dt_like) -> date | None:
    try:
        return parse(str(dt_like)).date() if dt_like else None
    except Exception:
        return None


def fmt_long(dt_like) -> str:
    """
    Formats a date into 'Month Day, Year' (e.g. 'October 8, 2025')
    If the input cannot be parsed as a date, returns the original string as-is.
    """
    if not dt_like:
        return ""
    try:
        d = dt_like if isinstance(dt_like, date) else parse(str(dt_like)).date()
        return f"{d.strftime('%B')} {d.day}, {d.year}"
    except Exception:
        # If not a normal date, just return the literal (e.g. "8th day of September, 2025")
        return str(dt_like)


def ensure_docx_template() -> Path:
    for p in TEMPLATE_CANDIDATES:
        if p.exists():
            return p
    raise SystemExit("Template not found. Place 'Motion to Modify Plan (template).docx' under templates/ .")


def warn_unresolved_placeholders(docx_path: Path):
    with ZipFile(docx_path, "r") as z:
        xml = z.read("word/document.xml").decode("utf-8", errors="ignore")
    leftovers = re.findall(r"{{[^}]+}}", xml)
    if leftovers:
        print("\nWARNING: Unresolved placeholders:")
        for tok in leftovers:
            print("  -", tok)


# -------------------- context builder --------------------
# Template placeholders expected (from Word template):
#   CourtDistrict, CourtDivision, CaseNumber, ChapterNumber, DebtorName,
#   ConfirmDate, DocketNumbConfirm, DocketNumbPlan, DateDelinquent,
#   DocketNumbNotice, DelinquentReason, ChangeInCircum, CurrentDate

def _as_text(val) -> str:
    if val is None:
        return ""
    if isinstance(val, (list, tuple)):
        # Join lists into a readable sentence.
        return " ".join(str(x).strip() for x in val if str(x).strip())
    return str(val)


def build_context(ai: dict) -> dict:
    # Header geography (use uppercase for court headers)
    district_raw = ai.get("court_district") or ""
    division_raw = ai.get("court_division") or ""

    # Case basics
    debtor_name    = ai.get("debtor_name") or ""
    case_number    = ai.get("case_no") or ""
    chapter_number = str(ai.get("chapter") or "")

    # Dates & docket refs
    confirm_dt      = parse_date(ai.get("confirm_date"))
    date_delinquent = parse_date(ai.get("date_delinquent"))

    docket_confirm = _as_text(ai.get("docket_confirm"))
    docket_plan    = _as_text(ai.get("docket_plan"))
    docket_notice  = _as_text(ai.get("docket_notice"))

    # Narrative text (accept string or list)
    delinquent_reason = _as_text(ai.get("delinquent_reason"))
    change_in_circum  = _as_text(ai.get("change_in_circum"))

    # Current date (optional in payload; default to today)
    current_raw = ai.get("current_date")
    current_dt = parse_date(current_raw) or date.today()

    return {
        "CourtDistrict": district_raw.upper(),
        "CourtDivision": division_raw.upper(),
        "CaseNumber": case_number,
        "ChapterNumber": chapter_number,
        "DebtorName": debtor_name,  # keep natural case in body
        "ConfirmDate": fmt_long(confirm_dt),
        "DocketNumbConfirm": docket_confirm,
        "DocketNumbPlan": docket_plan,
        "DateDelinquent": fmt_long(date_delinquent),
        "DocketNumbNotice": docket_notice,
        "DelinquentReason": delinquent_reason,
        "ChangeInCircum": change_in_circum,
        # Allow either formatted date or literal custom text
        "CurrentDate": fmt_long(current_raw),
    }


# -------------------- render --------------------
def render_docx(template_docx: Path, ctx: dict, name_slug: str) -> Path:
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    out_docx = OUT_DIR / f"{name_slug}.docx"
    doc = DocxTemplate(template_docx)
    doc.render(ctx)
    doc.save(out_docx)
    warn_unresolved_placeholders(out_docx)
    return out_docx


# -------------------- main --------------------
def main():
    template = ensure_docx_template()
    ai_data  = load_payload()
    ctx      = build_context(ai_data)
    out_docx = render_docx(template, ctx, OUTPUT_BASENAME)
    print("DOCX generated:", out_docx.resolve())


if __name__ == "__main__":
    main()























