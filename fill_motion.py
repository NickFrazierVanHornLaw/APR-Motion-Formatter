# fill_motion.py
# Run:
#   py -m pip install docxtpl jinja2 python-dateutil python-docx pywin32
#   py fill_motion.py

from pathlib import Path
from zipfile import ZipFile
import json, sys, re
from datetime import date, timedelta
from dateutil.parser import parse
from docxtpl import DocxTemplate
from docx_utils import insert_expedited_box, expand_marker_into_continuing_list, SEQ_MARK

BASE_DIR = Path(__file__).parent.resolve()
DATAFILE = BASE_DIR / "data" / "payload.json"
OUT_DIR  = BASE_DIR / "out"

TEMPLATE_CANDIDATES = [
    BASE_DIR / "templates" / "Expedited Motion to IMPOSE Auto Stay Temp.docx",
]

OUTPUT_BASENAME = "Expedited_Motion_to_Impose_Auto_Stay_FILLED"

# ---------- helpers ----------
def load_payload() -> dict:
    return json.loads(DATAFILE.read_text(encoding="utf-8"))

def parse_date(dt_like) -> date | None:
    try:
        return parse(str(dt_like)).date() if dt_like else None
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
    for p in TEMPLATE_CANDIDATES:
        if p.exists():
            return p
    raise SystemExit("Template not found.")

def warn_unresolved_placeholders(docx_path: Path):
    with ZipFile(docx_path, "r") as z:
        xml = z.read("word/document.xml").decode("utf-8", errors="ignore")
    leftovers = re.findall(r"{{[^}]+}}", xml)
    if leftovers:
        print("\nWARNING: Unresolved placeholders:")
        for tok in leftovers:
            print("  -", tok)

def ordinal_word(n: int) -> str:
    return {
        1: "First", 2: "Second", 3: "Third", 4: "Fourth", 5: "Fifth",
        6: "Sixth", 7: "Seventh", 8: "Eighth", 9: "Ninth", 10: "Tenth"
    }.get(n, f"{n}th")

def _normalize_list(val):
    if val is None:
        return []
    if isinstance(val, str):
        s = val.strip()
        return [s] if s else []
    return [str(x).strip() for x in val if x and str(x).strip()]

def compose_facts_lines(ai: dict) -> list[str]:
    facts = []
    # prior dismissed cases
    for idx, c in enumerate(ai.get("dismissed_cases", []), start=1):
        line = (
            f"Case No.: {c.get('number','')} (the “{ordinal_word(idx)} Case”), "
            f"was filed on {fmt_long(c.get('filed_on'))}, "
            f"and was dismissed on {fmt_long(c.get('dismissed_on'))} "
            f"(Dkt. No. {c.get('docket_no','')}) {c.get('trustees_reason','')}."
        )
        facts.append(line)

    # reasons / change / explanations (each supports str or list[str])
    facts.extend(_normalize_list(ai.get("dismissed_reasons")))
    facts.extend(_normalize_list(ai.get("change_in_circum")))
    facts.extend(_normalize_list(ai.get("additional_explanations")))
    return facts

# ---------- context ----------
def build_context(ai: dict) -> dict:
    # HEADER: uppercase | BODY: normal case
    court_district_raw = ai.get("court_district") or ""
    court_division_raw = ai.get("court_division") or ""

    petition_dt = parse_date(ai.get("petition_date"))
    petition_str = fmt_long(petition_dt)
    petition_plus30 = fmt_long(petition_dt + timedelta(days=30)) if petition_dt else ""
    motion_cal = fmt_long(ai.get("motion_calendar_date"))

    expedited_flag = ai.get("expedited", False)
    expedited_box = ""
    if expedited_flag:
        expedited_box = (
            "An expedited hearing on this motion is requested because the Debtor had a prior case "
            "dismissed within one year, and thus, this motion must be heard within the first 30 days "
            "of this case. The Judge's next regular Chapter 13 Motion Calendar is beyond that period. "
            f"Accordingly, a hearing date is requested on or before {petition_plus30}."
        )

    return {
        # HEADER (UPPERCASE)
        "CourtDistrict": court_district_raw.upper(),
        "CourtDivision": court_division_raw.upper(),

        # BODY (normal case)
        "CourtDistrictBody": court_district_raw,
        "CourtDivisionBody": court_division_raw,

        "DebtorName": (ai.get("debtor_name") or "").upper(),
        "CaseNumber": ai.get("case_no") or "",
        "ChapterNumber": str(ai.get("chapter") or ""),
        "MotionCalendarDate": motion_cal,
        "PetitionDate": petition_str,
        "PetitionDatePlus30": petition_plus30,
        "NumberOfDismissed": str(len(ai.get("dismissed_cases", []))),
        "Expedited": "EXPEDITED" if expedited_flag else "",
        "ExpeditedTrue": expedited_box,

        # dynamic list
        "SequencedFacts": SEQ_MARK,
        "_facts_lines": compose_facts_lines(ai),
    }

# ---------- render ----------
def render_docx(template_docx: Path, ctx: dict, name_slug: str) -> Path:
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    out_docx = OUT_DIR / f"{name_slug}.docx"
    facts_lines = ctx.pop("_facts_lines", [])

    doc = DocxTemplate(template_docx)
    doc.render(ctx)
    doc.save(out_docx)

    # expand AFTER render so numbering continues from the marker paragraph
    expand_marker_into_continuing_list(out_docx, facts_lines)
    warn_unresolved_placeholders(out_docx)
    return out_docx

# ---------- main ----------
def main():
    template = ensure_docx_template()
    ai_data  = load_payload()
    ctx      = build_context(ai_data)
    out_docx = render_docx(template, ctx, OUTPUT_BASENAME)

    if ctx.get("ExpeditedTrue"):
        try:
            insert_expedited_box(out_docx, ctx["ExpeditedTrue"])
        except Exception:
            pass

    print("DOCX generated:", out_docx.resolve())

if __name__ == "__main__":
    main()





















