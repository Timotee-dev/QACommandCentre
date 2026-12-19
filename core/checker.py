"""Clean files from the team: Excel templates with dropdowns, and a checker that highlights problems."""
import datetime as dt
import difflib
import io
import os
import shutil
import tempfile
import uuid

from django.conf import settings
from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from callover import register as reg
from callover.config import load_config
from callover.reader import ROLE_FIELDS, _assign_columns, _header_row, clean, key, to_date, to_number

from .models import Centre, ExceptionGuide

RED_FILL = PatternFill("solid", fgColor="F8C9C9")
AMBER_FILL = PatternFill("solid", fgColor="FFE9A8")
HEAD_FILL = PatternFill("solid", fgColor="C0272D")

LABELS = {"centre": "SERVICE CENTRE", "sol": "SOL ID", "region": "REGION", "area": "AREA", "date": "DATE",
          "days": "NO OF DAYS", "exc_count": "NO OF EXCEPTIONS", "exc_type": "EXCEPTION", "status": "STATUS",
          "owner": "TICKET OWNER", "category": "TYPE", "severity": "RISK LEVEL", "count": "COUNT", "amount": "AMOUNT",
          "currency": "CURRENCY", "age": "AGE (DAYS)", "ref": "REFERENCE"}


# ----------------------------------------------------------------- templates
def template_options():
    return [{"id": "callover", "name": "Call-over attestation (weekly)"}] + [{"id": t["id"], "name": t["name"]} for t in reg.load_types()]


def _lists_sheet(wb, columns):
    ws = wb.create_sheet("Lists")
    refs = {}
    for i, (name, values) in enumerate(columns.items(), 1):
        letter = get_column_letter(i)
        ws.cell(1, i, name).font = Font(bold=True)
        for j, v in enumerate(values, 2):
            ws.cell(j, i, v)
        refs[name] = f"=Lists!${letter}$2:${letter}${max(2, len(values) + 1)}"
        ws.column_dimensions[letter].width = 34
    ws.sheet_state = "hidden"
    return refs


def _sheet(wb, title, headers, first=False):
    ws = wb.active if first else wb.create_sheet(title)
    ws.title = title
    ws.append(headers)
    for c in ws[1]:
        c.fill, c.font = HEAD_FILL, Font(bold=True, color="FFFFFF")
    for i, h in enumerate(headers, 1):
        ws.column_dimensions[get_column_letter(i)].width = max(14, len(h) + 6)
    ws.freeze_panes = "A2"
    return ws


def _validate(ws, headers, col_name, ref, prompt):
    if col_name not in headers or not ref:
        return
    letter = get_column_letter(headers.index(col_name) + 1)
    dv = DataValidation(type="list", formula1=ref, allow_blank=True, showErrorMessage=False)
    dv.prompt, dv.promptTitle, dv.showInputMessage = prompt, col_name.title(), True
    ws.add_data_validation(dv)
    dv.add(f"{letter}2:{letter}2000")


def _date_format(ws, headers, col_name):
    if col_name in headers:
        letter = get_column_letter(headers.index(col_name) + 1)
        for r in range(2, 2001):
            ws[f"{letter}{r}"].number_format = "dd/mm/yyyy"


def build_template(type_id):
    centres = [c.name for c in Centre.objects.order_by("name")]
    regions = sorted({(c.region or "").upper() for c in Centre.objects.exclude(region="")})
    wb = Workbook()
    if type_id == "callover":
        guides = [g.name for g in ExceptionGuide.objects.all()]
        refs = _lists_sheet(wb, {"Centres": centres, "Regions": regions, "Status": ["PENDING", "RESOLVED"], "Exceptions": guides})
        specs = [("OUTSTANDING", ["S/N", "SOL ID", "SERVICE CENTRE", "REGION", "CALL-OVER DATE"]),
                 ("EXCEPTION", ["S/N", "DATE", "SOL ID", "SERVICE CENTRE", "REGION", "EXCEPTION", "NO OF EXCEPTIONS", "STATUS"]),
                 ("COMPLETED", ["S/N", "SOL ID", "SERVICE CENTRE", "REGION"])]
        for i, (title, headers) in enumerate(specs):
            ws = _sheet(wb, title, headers, first=(i == 0))
            _validate(ws, headers, "SERVICE CENTRE", refs["Centres"] if centres else None, "Pick the centre from the list.")
            _validate(ws, headers, "REGION", refs["Regions"] if regions else None, "Pick the region.")
            _validate(ws, headers, "STATUS", refs["Status"], "PENDING or RESOLVED")
            _validate(ws, headers, "EXCEPTION", refs["Exceptions"] if guides else None, "Pick the exception type (or type a new one).")
            _date_format(ws, headers, "CALL-OVER DATE")
            _date_format(ws, headers, "DATE")
        name = "Call-over attestation TEMPLATE.xlsx"
    else:
        t = reg.type_by_id(type_id)
        if not t:
            return None, None
        order = ["ref", "centre", "region", "area", "category", "severity", "status", "count", "amount", "currency", "date", "age"]
        fields = [f for f in order if f in t["fields"] and not (f == "age" and "date" in t["fields"])]
        headers = ["S/N"] + [t["fields"][f][0].upper() for f in fields]
        lb = t.get("labels", {})
        status_vals = [w.upper() for w in (t.get("open_words", [])[:3] + t.get("closed_words", [])[:3])]
        cats = [g.name for g in ExceptionGuide.objects.all()] if type_id == "exceptions" else []
        refs = _lists_sheet(wb, {"Centres": centres, "Regions": regions, "Status": status_vals, "Risk": ["High", "Medium", "Low"],
                                 "Types": cats})
        ws = _sheet(wb, t["name"][:30].replace("/", "-"), headers, first=True)
        hmap = {f: t["fields"][f][0].upper() for f in fields}
        _validate(ws, headers, hmap.get("centre"), refs["Centres"] if centres else None, "Pick the centre from the list.")
        _validate(ws, headers, hmap.get("region"), refs["Regions"] if regions else None, "Pick the region.")
        _validate(ws, headers, hmap.get("status"), refs["Status"],
                  f"{lb.get('open', 'Open')}: e.g. {', '.join(t.get('open_words', [])[:2])}. {lb.get('closed', 'Closed')}: e.g. {', '.join(t.get('closed_words', [])[:2])}.")
        _validate(ws, headers, hmap.get("severity"), refs["Risk"], "High, Medium or Low")
        _validate(ws, headers, hmap.get("category"), refs["Types"] if cats else None, "Pick the exception type (or type a new one).")
        _date_format(ws, headers, hmap.get("date"))
        name = f"{t['name'].replace('/', '-').replace('&', 'and')} TEMPLATE.xlsx"
    notes = wb.create_sheet("How to fill")
    for line in ["Fill one row per item. Keep the column headings exactly as they are.",
                 "Use the dropdowns for service centre, region and status where they appear, so names match exactly.",
                 "Dates as dd/mm/yyyy. Numbers without text (e.g. 3, not '3 days').",
                 "Before sending, the Head of QA's app can check the file and highlight anything to fix."]:
        notes.append([line])
    notes.column_dimensions["A"].width = 100
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue(), name


# ------------------------------------------------------------------- checker
def _known_centres():
    names = {key(c.name): c.name for c in Centre.objects.all()}
    return names


def _rows_with_numbers(ws):
    out = []
    for i, r in enumerate(ws.iter_rows(values_only=True), 1):
        if any(clean(c) for c in r):
            out.append((i, list(r)))
    return out


def _check_sheet(ws, mapping, header_idx, rows, fields_kind, issues, known, rtype=None, role=None):
    """rows: [(excel_row, values)], mapping: field -> column index."""
    seen = {}
    data = rows[header_idx + 1:]
    known_keys = list(known)
    for excel_row, vals in data:
        get = lambda f: vals[mapping[f]] if f in mapping and mapping[f] < len(vals) else None
        centre = clean(get("centre")) if "centre" in mapping else None
        if centre is not None and key(centre) in ("total", "grand total"):
            continue

        def add(field, level, msg):
            col = get_column_letter(mapping[field] + 1) if field in mapping else "A"
            issues.append({"sheet": ws.title, "row": excel_row, "col": col, "field": field, "level": level, "msg": msg})

        if "centre" in mapping:
            if not centre:
                if any(clean(v) for v in vals):
                    add("centre", "error", "Service centre is blank.")
            elif len(known) >= 5 and key(centre) not in known:
                close = difflib.get_close_matches(key(centre), known_keys, n=1, cutoff=0.75)
                add("centre", "warning", f"'{centre}' isn't a known service centre"
                    + (f". Did you mean '{known[close[0]]}'?" if close else ". Check the spelling."))
        if "date" in mapping:
            v = get("date")
            if clean(v) and not to_date(v, allow_serial=True):
                add("date", "error", f"'{clean(v)}' is not a valid date (use dd/mm/yyyy).")
            elif not clean(v) and role == "outstanding":
                add("date", "warning", "Call-over date is blank.")
        for f in ("days", "exc_count", "count", "age"):
            if f in mapping:
                v = get(f)
                if clean(v) and to_number(v) is None:
                    add(f, "error", f"'{clean(v)}' should be a number.")
        if "amount" in mapping:
            v = get("amount")
            if clean(v) and reg._money(v) is None:
                add("amount", "error", f"'{clean(v)}' should be an amount.")
        if "status" in mapping:
            v = clean(get("status"))
            if not v:
                add("status", "warning", "Status is blank.")
            elif rtype is not None and reg._status_open(v, rtype) is None:
                add("status", "warning", f"Status '{v}' isn't recognised as {rtype.get('labels', {}).get('open', 'open')} "
                                         f"or {rtype.get('labels', {}).get('closed', 'closed')}.")
            elif rtype is None and role == "exception":
                words = [key(w) for w in load_config().get("pending_status_words", [])] + ["resolved", "closed", "done", "treated"]
                if not any(w and w in key(v) for w in words):
                    add("status", "warning", f"Status '{v}' isn't recognised (use PENDING or RESOLVED).")
        for f in ("category", "exc_type"):
            if f in mapping and not clean(get(f)):
                add(f, "warning", "Exception / type is blank.")
        sig = tuple(clean(get(f)) for f in sorted(mapping))
        if any(sig):
            if sig in seen:
                issues.append({"sheet": ws.title, "row": excel_row, "col": "A", "field": "row", "level": "warning",
                               "msg": f"Looks like a duplicate of row {seen[sig]}."})
            else:
                seen[sig] = excel_row
    return len(data)


def check_file(uploaded):
    """Returns a result dict and saves an annotated copy for download."""
    from . import services
    cfg = load_config()
    folder = settings.DATA_DIR / "checks"
    folder.mkdir(exist_ok=True)
    token = uuid.uuid4().hex
    src = folder / f"{token}_source.xlsx"
    with open(src, "wb") as fh:
        for chunk in uploaded.chunks():
            fh.write(chunk)
    name = os.path.basename(uploaded.name)
    issues, sheets_checked, rows_checked = [], [], 0
    known = _known_centres()
    tmp = tempfile.mkdtemp()
    try:
        path = os.path.join(tmp, "f.xlsx")
        shutil.copyfile(src, path)
        strong, weak = services._is_callover(path, cfg)
        found = reg.detect(path) if not strong else []
        is_callover = strong or (weak and (not found or found[0][0] < 12))
        wb = load_workbook(path, data_only=True)
        kind = "Call-over attestation"
        if is_callover:
            words = cfg["sheet_keywords"]
            for role in ("exception", "outstanding", "completed"):
                ws = next((w for w in wb.worksheets if any(key(x) and key(x) in key(w.title) for x in words.get(role, []))), None)
                if ws is None:
                    issues.append({"sheet": "-", "row": 0, "col": "", "field": "sheet", "level": "error",
                                   "msg": f"No {role.upper()} sheet found."})
                    continue
                rows = _rows_with_numbers(ws)
                values = [v for _, v in rows]
                h = _header_row(values, cfg, ROLE_FIELDS[role])
                if h is None:
                    issues.append({"sheet": ws.title, "row": 0, "col": "", "field": "sheet", "level": "error",
                                   "msg": "Couldn't find the header row (needs a 'Service Centre' column)."})
                    continue
                mapping = _assign_columns(values[h], values[h + 1:], cfg, ROLE_FIELDS[role])
                rows_checked += _check_sheet(ws, mapping, h, rows, "callover", issues, known, role=role)
                sheets_checked.append(ws.title)
        else:
            if not found:
                return {"error": "I couldn't tell which report this is. Check the headings match the template."}
            _, rtype, sheet = found[0]
            kind = rtype["name"]
            ws = wb[sheet]
            rows = _rows_with_numbers(ws)
            values = [v for _, v in rows]
            h, mapping, _ = reg._map_sheet(values, rtype)
            rows_checked += _check_sheet(ws, mapping, h, rows, "register", issues, known, rtype=rtype)
            sheets_checked.append(ws.title)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)

    # annotated copy
    out = folder / f"{token}_checked.xlsx"
    wb = load_workbook(src)
    for it in issues:
        if it["row"] and it["sheet"] in wb.sheetnames:
            cell = wb[it["sheet"]][f"{it['col']}{it['row']}"]
            cell.fill = RED_FILL if it["level"] == "error" else AMBER_FILL
            note = (cell.comment.text + "\n" if cell.comment else "") + it["msg"]
            cell.comment = Comment(note, "QA Command Centre")
    rs = wb.create_sheet("Check results", 0)
    rs.append([f"Check results for {name} – {dt.datetime.now():%d %b %Y %H:%M}"])
    rs["A1"].font = Font(bold=True, size=13, color="C0272D")
    rs.append([f"{sum(i['level'] == 'error' for i in issues)} errors (red) and {sum(i['level'] == 'warning' for i in issues)} warnings (amber). Problem cells are highlighted on their sheets; hover for the note."])
    rs.append([])
    rs.append(["Level", "Sheet", "Row", "Column", "Problem"])
    for c in rs[4]:
        c.font = Font(bold=True)
    for it in issues:
        rs.append([it["level"].upper(), it["sheet"], it["row"] or "", it["col"], it["msg"]])
    for col, w in zip("ABCDE", [10, 22, 8, 8, 90]):
        rs.column_dimensions[col].width = w
    wb.save(out)
    src.unlink(missing_ok=True)
    return {"token": token, "name": name, "kind": kind, "sheets": sheets_checked, "rows": rows_checked,
            "issues": issues, "errors": sum(i["level"] == "error" for i in issues),
            "warnings": sum(i["level"] == "warning" for i in issues),
            "checked_name": os.path.splitext(name)[0] + " - CHECKED.xlsx"}
