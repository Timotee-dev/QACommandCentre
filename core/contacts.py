"""Area Manager contact list: import from Excel, export a pre-filled template, and matching."""
import io

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill

from callover.reader import ReadError, clean, key

from .models import Centre, Contact

SYN = {
    "centre": ["service centre", "service center", "branch", "branch name", "centre", "center", "sol name"],
    "area": ["area", "area office", "area name"],
    "region": ["region", "zone"],
    "name": ["area manager", "manager name", "manager", "name", "contact name", "bsm", "service manager", "head"],
    "email": ["email", "e-mail", "email address", "manager email", "area manager email"],
    "cc": ["cc", "regional manager email", "rm email", "copy", "cc email"],
    "escalate_to": ["escalate to", "escalation", "escalation email", "escalate"],
}
EXCLUDE = {"area": ["manager", "email"], "region": ["manager", "email"], "centre": ["manager", "email", "code"],
           "name": ["email", "centre", "center", "branch", "area office", "region"]}


def _score(header, field):
    h = key(header)
    if not h or any(x in h for x in EXCLUDE.get(field, [])):
        return 0
    best = 0
    for s in SYN[field]:
        if h == s:
            best = max(best, 100 + len(s))
        elif s in h:
            best = max(best, 10 + len(s))
    return best


def import_contacts(file_obj):
    try:
        wb = load_workbook(file_obj, data_only=True)
    except Exception as exc:
        raise ReadError(f"Couldn't open that file as an Excel workbook ({exc}).")
    created = updated = skipped = 0
    for ws in wb.worksheets:
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
        header_i, mapping = None, {}
        for i, row in enumerate(rows[:20]):
            cand = []
            for col, cell in enumerate(row):
                for field in SYN:
                    s = _score(cell, field)
                    if s:
                        cand.append((s, col, field))
            cand.sort(reverse=True)
            m, used = {}, set()
            for s, col, field in cand:
                if field not in m and col not in used:
                    m[field] = col
                    used.add(col)
            if "email" in m and any(k in m for k in ("centre", "area", "region")):
                header_i, mapping = i, m
                break
        if header_i is None:
            continue
        for row in rows[header_i + 1:]:
            get = lambda f: clean(row[mapping[f]]) if f in mapping and mapping[f] < len(row) else ""
            email = get("email")
            if not email or "@" not in email:
                skipped += 1
                continue
            for scope in ("centre", "area", "region"):
                label = get(scope)
                if label:
                    break
            else:
                skipped += 1
                continue
            obj, was_new = Contact.objects.update_or_create(
                scope=scope, key=key(label),
                defaults={"label": label, "name": get("name"), "email": email,
                          "cc": get("cc"), "escalate_to": get("escalate_to")})
            created += was_new
            updated += not was_new
    if not (created or updated):
        raise ReadError("No contacts found. The sheet needs an Email column plus a Service Centre, Area or Region column.")
    return created, updated, skipped


def template_workbook():
    """Every known centre, pre-filled with region/area, so only names and emails need typing."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Contacts"
    headers = ["Service Centre", "Area", "Region", "Area Manager", "Email", "CC (from 2nd notice)", "Escalate To (escalation)"]
    ws.append(headers)
    fill = PatternFill("solid", fgColor="C0272D")
    for c in ws[1]:
        c.fill, c.font = fill, Font(bold=True, color="FFFFFF")
    existing = {(c.scope, c.key): c for c in Contact.objects.all()}
    for centre in Centre.objects.order_by("region", "name"):
        c = existing.get(("centre", centre.key))
        ws.append([centre.name, centre.area, centre.region.title(), c.name if c else "", c.email if c else "",
                   c.cc if c else "", c.escalate_to if c else ""])
    for c in Contact.objects.exclude(scope="centre"):
        row = ["", c.label if c.scope == "area" else "", c.label if c.scope == "region" else "",
               c.name, c.email, c.cc, c.escalate_to]
        ws.append(row)
    for col, w in zip("ABCDEFG", [32, 24, 20, 24, 34, 34, 34]):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"
    notes = wb.create_sheet("How to fill")
    for line in [
        "Fill in Area Manager and Email for each service centre.",
        "Several emails? Separate them with a semicolon (;).",
        "CC is added from the 2nd notice (e.g. the Regional Manager).",
        "Escalate To is added at escalation level (e.g. Head of Operations).",
        "Same manager for a whole area or region? Add one row with only the Area or Region filled, and leave Service Centre blank.",
        "Save, then upload this file on the Contacts page.",
    ]:
        notes.append([line])
    notes.column_dimensions["A"].width = 110
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


class ContactBook:
    """Fast lookups: centre → area → region."""

    def __init__(self):
        self.by = {(c.scope, c.key): c for c in Contact.objects.all()}

    def find(self, centre, region=""):
        for scope, value in (("centre", centre.name), ("area", centre.area), ("region", region or centre.region)):
            if value:
                c = self.by.get((scope, key(value)))
                if c:
                    return c
        return None
