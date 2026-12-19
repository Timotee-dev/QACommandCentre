"""Exception library: matching exception wording to a guide, Excel import/export, and the risk review deck."""
import datetime as dt
import difflib
import io
from collections import OrderedDict

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from pptx.enum.shapes import MSO_SHAPE

from callover.analysis import fmt_int, plural
from callover.config import find_file, load_config
from callover.deck import BOTTOM, CW, MX, TOP, W, H, Deck
from callover.reader import ReadError, clean, key

from .models import ExceptionGuide, RegisterItem

RISK_ORDER = {"High": 0, "Medium": 1, "Low": 2}


class Matcher:
    def __init__(self):
        self.guides = list(ExceptionGuide.objects.all())
        self.names = {}
        for g in self.guides:
            self.names[key(g.name)] = g
            for a in g.aliases.splitlines():
                if key(a):
                    self.names[key(a)] = g
        self.cache = {}

    def find(self, text):
        k = key(text)
        if not k:
            return None
        if k in self.cache:
            return self.cache[k]
        g = self.names.get(k)
        if g is None:
            for nk, cand in sorted(self.names.items(), key=lambda kv: -len(kv[0])):
                if len(nk) >= 6 and (nk in k or (len(k) >= 6 and k in nk)):
                    g = cand
                    break
        if g is None:
            close = difflib.get_close_matches(k, list(self.names), n=1, cutoff=0.78)
            g = self.names[close[0]] if close else None
        self.cache[k] = g
        return g


def _risk_from(sev_counts):
    """Majority risk word from the report's own severity column (High/Medium/Low…)."""
    best = None
    for name, n in sorted(sev_counts.items(), key=lambda kv: -kv[1]):
        for r in RISK_ORDER:
            if r.lower() in name.lower():
                return r
        best = best or name
    return None


def risk_rows(rr):
    """One row per exception type in a report, enriched from the library."""
    m = Matcher()
    groups = OrderedDict()
    for it in RegisterItem.objects.filter(report=rr):
        g = groups.setdefault(it.category or "Not specified",
                              {"name": it.category or "Not specified", "count": 0, "open": 0, "centres": set(), "sev": {}})
        g["count"] += it.count
        g["open"] += it.count if it.is_open else 0
        if it.centre_name:
            g["centres"].add(it.centre_name)
        if it.severity:
            g["sev"][it.severity] = g["sev"].get(it.severity, 0) + it.count
    rows = []
    for g in groups.values():
        guide = m.find(g["name"])
        risk = (guide.risk if guide else None) or _risk_from(g["sev"]) or "Medium"
        rows.append({"name": g["name"], "count": g["count"], "open": g["open"], "centres": len(g["centres"]),
                     "centre_names": sorted(g["centres"]), "risk": risk, "guide": guide,
                     "effect": guide.effect if guide else "", "action": guide.preventive_action if guide else ""})
    rows.sort(key=lambda r: (RISK_ORDER.get(r["risk"], 3), -r["count"], r["name"]))
    return rows


# ------------------------------------------------------------ Excel in / out
HEADERS = ["Exception", "Other wordings (separate with ;)", "Risk (High/Medium/Low)", "Effect if it crystallises",
           "Preventive action", "Training topic"]


def export_workbook():
    wb = Workbook()
    ws = wb.active
    ws.title = "Exception library"
    ws.append(HEADERS)
    for c in ws[1]:
        c.fill, c.font = PatternFill("solid", fgColor="C0272D"), Font(bold=True, color="FFFFFF")
    for g in ExceptionGuide.objects.all():
        ws.append([g.name, "; ".join(a for a in g.aliases.splitlines() if a.strip()), g.risk, g.effect,
                   g.preventive_action, g.training_topic])
    for col, w in zip("ABCDEF", [38, 34, 14, 60, 60, 32]):
        ws.column_dimensions[col].width = w
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.freeze_panes = "A2"
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def import_workbook(file_obj):
    try:
        wb = load_workbook(file_obj, data_only=True)
    except Exception as exc:
        raise ReadError(f"Couldn't open that file as an Excel workbook ({exc}).")
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    hi = next((i for i, r in enumerate(rows[:10]) if any("exception" in key(c) for c in r)), None)
    if hi is None:
        raise ReadError("The first column heading should be 'Exception'. Download the library to see the layout.")
    head = [key(c) for c in rows[hi]]

    def col(*words):
        return next((i for i, h in enumerate(head) if any(w in h for w in words)), None)

    ci = {"name": col("exception"), "aliases": col("wording", "alias"), "risk": col("risk"), "effect": col("effect"),
          "action": col("preventive", "action"), "topic": col("training", "topic")}
    made = updated = 0
    for r in rows[hi + 1:]:
        get = lambda f: clean(r[ci[f]]) if ci[f] is not None and ci[f] < len(r) else ""
        name = get("name")
        if not name:
            continue
        risk = get("risk").title()
        obj, new = ExceptionGuide.objects.update_or_create(name=name, defaults={
            "aliases": "\n".join(a.strip() for a in get("aliases").split(";") if a.strip()),
            "risk": risk if risk in RISK_ORDER else "Medium", "effect": get("effect"),
            "preventive_action": get("action"), "training_topic": get("topic")})
        made += new
        updated += not new
    return made, updated


# ------------------------------------------------------------ risk review deck
def build_risk_review(rr, out_path):
    cfg = load_config()
    rows = risk_rows(rr)
    d = Deck(cfg, find_file(cfg.get("template_file", "")))
    title = "Quality Assurance Risk Review"
    d.footer_text = f"{cfg.get('division', '')}  |  {title}  |  {rr.label}"
    total = sum(r["count"] for r in rows)
    tiers = OrderedDict((t, [r for r in rows if r["risk"] == t]) for t in ("High", "Medium", "Low"))

    s = d.new_slide(numbered=False)
    d.rect(s, 0, 0, 6.4, H, "primary")
    d.rect(s, 5.55, -0.9, 2.2, 2.2, "dark", shape=MSO_SHAPE.OVAL)
    d.text(s, 0.7, 1.25, 5.3, 0.4, cfg.get("organisation", "").upper(), size=13, bold=True, color="white")
    d.rect(s, 0.7, 1.75, 0.9, 0.06, "white")
    d.text(s, 0.7, 2.0, 5.4, 2.0, title, size=34, bold=True, color="white", spacing=0.95)
    d.text(s, 0.7, 4.2, 5.4, 0.6, rr.label_long, size=20, color="white")
    d.text(s, 0.7, 4.8, 5.4, 0.8, "Engagement with Area Managers on recurring exceptions", size=14, italic=True, color="white")
    d.text(s, 7.1, 6.0, 5.6, 0.4, f"Date: {dt.date.today():%d %B %Y}", size=13, color="muted")

    s = d.new_slide("Overview", f"{plural(total, 'exception')} from the {rr.type_name}, grouped by risk")
    cards = [(fmt_int(total), "Exceptions", f"{len(rows)} types", "ink")]
    for t, col in (("High", "dark"), ("Medium", "primary"), ("Low", "ash")):
        n = sum(r["count"] for r in tiers[t])
        cards.append((fmt_int(n), f"{t} risk", f"{len(tiers[t])} exception types", col))
    cw = (CW - 0.22 * 3) / 4
    for i, (v, lab, note, col) in enumerate(cards):
        d.stat_card(s, MX + i * (cw + 0.22), TOP, cw, 1.6, v, lab, note, accent=col)
    hi = tiers["High"]
    body = [f"High-risk exceptions account for {fmt_int(sum(r['count'] for r in hi))} of {fmt_int(total)} "
            f"({round(100 * sum(r['count'] for r in hi) / total, 1) if total else 0}%)."]
    if hi:
        body.append(f"The most frequent high-risk exception is '{hi[0]['name']}' ({fmt_int(hi[0]['count'])}, across "
                    f"{plural(hi[0]['centres'], 'centre')}).")
    body.append("The following slides set out, for each exception, the effect if the risk crystallises and the "
                "preventive action expected from service centres.")
    d.insight(s, MX, TOP + 1.9, CW, BOTTOM - TOP - 1.9, body, title="Key messages")

    for tier, items in tiers.items():
        if not items:
            continue
        per = 4
        pages = [items[i:i + per] for i in range(0, len(items), per)]
        for pi, page in enumerate(pages, 1):
            suffix = f" ({pi} of {len(pages)})" if len(pages) > 1 else ""
            s = d.new_slide(f"{tier} Risk Exceptions{suffix}", "What could happen, and what must be done to prevent it")
            table_rows = [[r["name"], f"{fmt_int(r['count'])} · {r['centres']} centres",
                           r["effect"] or "Add the effect in the Exception Library.",
                           r["action"] or "Add the preventive action in the Exception Library."] for r in page]
            colour = {"High": "dark", "Medium": "primary", "Low": "ash"}[tier]
            d.table(s, MX, TOP, CW, BOTTOM - TOP, ["Exception", "Volume", "Effect if it crystallises", "Preventive action"],
                    table_rows, [2.6, 1.2, 4.3, 4.3], ["l", "c", "l", "l"], max_row_h=1.3, font_size=12,
                    styler=lambda r, c, v, colour=colour: {"bold": True, "color": colour} if c == 0 else {})

    exposure = {}
    for r in rows:
        if r["risk"] == "High":
            for c in r["centre_names"]:
                exposure[c] = exposure.get(c, 0) + 1
    top = sorted(exposure.items(), key=lambda kv: (-kv[1], kv[0]))[:12]
    if top:
        s = d.new_slide("Centres Most Exposed to High Risk", "Number of different high-risk exception types per centre")
        d.bar_chart(s, MX, TOP, 8.4, BOTTOM - TOP, [n for n, _ in top], [("High-risk types", [v for _, v in top], "dark")],
                    horizontal=True, number_format="#,##0", gap=40)
        d.insight(s, MX + 8.7, TOP, CW - 8.7, BOTTOM - TOP,
                  [f"{top[0][0]} shows {plural(top[0][1], 'different high-risk exception type')}.",
                   "Centres with several high-risk types should receive a focused review and Area Manager visit."],
                  title="Reading the chart")

    missing = [r["name"] for r in rows if not r["guide"]]
    s = d.new_slide("Appendix: Method & Notes", "How exceptions were grouped")
    notes = [[("Source: ", {"bold": True}), (f"{rr.type_name}, {rr.label_long} ({rr.source_name}).", {})],
             [("Risk rating: ", {"bold": True}), ("From the Exception Library; otherwise the report's own risk column.", {})]]
    if missing:
        notes.append([("Not yet in the library: ", {"bold": True}), ("; ".join(missing[:12]) + ("…" if len(missing) > 12 else ""), {})])
    d.rect(s, MX, TOP, CW, BOTTOM - TOP, "card", shape=MSO_SHAPE.ROUNDED_RECTANGLE)
    d.text(s, MX + 0.4, TOP + 0.3, CW - 0.8, BOTTOM - TOP - 0.5, notes, size=15, spacing=1.15, space_after=12)
    s = d.new_slide(numbered=False)
    d.rect(s, 0, 0, W, H, "primary")
    d.rect(s, W - 3.2, H - 2.6, 4.4, 4.4, "dark", shape=MSO_SHAPE.OVAL)
    d.text(s, 0, 2.55, W, 1.2, "Thank You", size=54, bold=True, color="white", align="c", anchor="m")
    d.save(out_path)
    return out_path
