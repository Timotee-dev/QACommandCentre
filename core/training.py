"""Training needs from real exception data, and a training deck in the style of her past sessions."""
import datetime as dt
from collections import OrderedDict

from pptx.enum.shapes import MSO_SHAPE

from callover.analysis import fmt_int, plural
from callover.config import find_file, load_config
from callover.deck import BOTTOM, CW, MX, TOP, W, H, Deck

from .library import Matcher
from .models import ExceptionItem, RegisterItem

RISK_WEIGHT = {"High": 3, "Medium": 2, "Low": 1}
OTHER = "Other / not yet in the library"


def _month(d):
    return d.replace(day=1)


def _events():
    """(month, exception wording, count, centre name, region) from call-over exceptions and exception reports."""
    out = []
    for e in ExceptionItem.objects.select_related("period", "centre"):
        out.append((_month(e.period.end), e.exc_type or "Not specified", e.count, e.centre.name, e.centre.region))
    for it in RegisterItem.objects.filter(report__report_type="exceptions").select_related("report"):
        out.append((_month(it.report.end), it.category or "Not specified", it.count, it.centre_name, it.region))
    return out


def analyse():
    events = _events()
    if not events:
        return {"topics": [], "latest": None, "previous": None}
    months = sorted({e[0] for e in events})
    latest = months[-1]
    previous = months[-2] if len(months) > 1 else None
    m = Matcher()
    topics = OrderedDict()
    for month, wording, n, centre, region in events:
        g = m.find(wording)
        name = (g.training_topic if g and g.training_topic else None) or OTHER
        t = topics.setdefault(name, {"name": name, "latest": 0, "previous": 0, "total": 0, "centres": {}, "regions": {},
                                     "types": {}, "guides": {}, "risk_pts": 0.0})
        t["total"] += n
        if month == latest:
            t["latest"] += n
            t["centres"][centre] = t["centres"].get(centre, 0) + n
            if region:
                t["regions"][region.title()] = t["regions"].get(region.title(), 0) + n
            t["types"][wording] = t["types"].get(wording, 0) + n
            t["risk_pts"] += n * RISK_WEIGHT.get(g.risk if g else "Medium", 2)
            if g:
                t["guides"][g.pk] = g
        elif month == previous:
            t["previous"] += n
    rows = []
    for t in topics.values():
        if not t["latest"]:
            continue
        trend = ((t["latest"] - t["previous"]) / t["previous"] * 100) if t["previous"] else None
        avg_risk = t["risk_pts"] / t["latest"]
        priority = t["latest"] * avg_risk * (1 + max(trend or 0, 0) / 100) * (1 + len(t["centres"]) / 50)
        rows.append({**t, "trend": round(trend, 1) if trend is not None else None, "avg_risk": round(avg_risk, 2),
                     "priority": priority, "n_centres": len(t["centres"]),
                     "top_centres": sorted(t["centres"].items(), key=lambda kv: -kv[1])[:6],
                     "top_regions": sorted(t["regions"].items(), key=lambda kv: -kv[1])[:4],
                     "top_types": sorted(t["types"].items(), key=lambda kv: -kv[1])[:6],
                     "guide_list": list(t["guides"].values())})
    rows.sort(key=lambda r: (r["name"] == OTHER, -r["priority"]))
    for i, r in enumerate(rows, 1):
        r["rank"] = i
        r["slug"] = str(i)
        why = [f"{fmt_int(r['latest'])} exceptions in {latest:%B %Y}"]
        if r["trend"] is not None:
            why.append(f"{'up' if r['trend'] > 0 else 'down'} {abs(r['trend']):g}% on {previous:%B}")
        why.append(f"across {plural(r['n_centres'], 'centre')}")
        r["why"] = ", ".join(why)
    return {"topics": rows, "latest": latest, "previous": previous}


def build_deck(topic, latest, out_path):
    cfg = load_config()
    d = Deck(cfg, find_file(cfg.get("template_file", "")))
    d.footer_text = f"{cfg.get('division', '')}  |  Training: {topic['name']}"
    s = d.new_slide(numbered=False)
    d.rect(s, 0, 0, 6.4, H, "primary")
    d.rect(s, 5.55, -0.9, 2.2, 2.2, "dark", shape=MSO_SHAPE.OVAL)
    d.text(s, 0.7, 1.25, 5.3, 0.4, "QA TRAINING SESSION", size=13, bold=True, color="white")
    d.rect(s, 0.7, 1.75, 0.9, 0.06, "white")
    d.text(s, 0.7, 2.0, 5.4, 2.2, topic["name"], size=32, bold=True, color="white", spacing=0.95)
    d.text(s, 0.7, 4.4, 5.4, 0.6, "For Service Managers, QA Specialists & Area Managers", size=15, italic=True, color="white")
    d.text(s, 7.1, 6.0, 5.6, 0.4, f"{dt.date.today():%B %Y}", size=13, color="muted")

    s = d.new_slide("Why This Matters", f"What our own QA findings showed in {latest:%B %Y}")
    cards = [(fmt_int(topic["latest"]), "Exceptions", f"in {latest:%B %Y}", "primary"),
             (fmt_int(topic["n_centres"]), "Service Centres", "affected", "dark")]
    if topic["trend"] is not None:
        cards.append((f"{topic['trend']:+g}%", "Change", "vs previous month", "primary" if topic["trend"] > 0 else "good"))
    cw = (CW - 0.22 * (len(cards) - 1)) / len(cards)
    for i, (v, lab, note, col) in enumerate(cards):
        d.stat_card(s, MX + i * (cw + 0.22), TOP, cw, 1.6, v, lab, note, accent=col)
    body = [f"These exceptions point to gaps in {topic['name'].lower()}."]
    if topic["top_regions"]:
        body.append("Most affected regions: " + ", ".join(f"{r} ({fmt_int(n)})" for r, n in topic["top_regions"]) + ".")
    body.append("Every exception is a control that didn't work as designed. Today is about closing that gap together.")
    d.insight(s, MX, TOP + 1.9, CW, BOTTOM - TOP - 1.9, body, title="Key message")

    types = topic["top_types"]
    if types:
        m = Matcher()
        s = d.new_slide("What Goes Wrong", "The exceptions behind this topic, and what they can lead to")
        rows = []
        for wording, n in types[:5]:
            g = m.find(wording)
            rows.append([wording, fmt_int(n), g.risk if g else "—", (g.effect if g else "") or "—"])
        d.table(s, MX, TOP, CW, BOTTOM - TOP, ["Exception", "Count", "Risk", "If the risk crystallises…"], rows,
                [3.2, 0.9, 1.25, 6.85], ["l", "c", "c", "l"], max_row_h=1.0, font_size=13)

    actions = [g.preventive_action for g in topic["guide_list"] if g.preventive_action]
    s = d.new_slide("How We Prevent It", "The standard we expect at every service centre")
    paras = []
    for i, a in enumerate(actions[:6], 1):
        paras.append([(f"{i}.  ", {"bold": True, "color": "primary"}), (a, {})])
    if not paras:
        paras = ["Add preventive actions for these exceptions in the Exception Library."]
    d.rect(s, MX, TOP, CW, BOTTOM - TOP, "card", shape=MSO_SHAPE.ROUNDED_RECTANGLE)
    d.rect(s, MX, TOP + 0.25, 0.07, BOTTOM - TOP - 0.5, "primary")
    d.text(s, MX + 0.4, TOP + 0.3, CW - 0.8, BOTTOM - TOP - 0.5, paras, size=17, spacing=1.15, space_after=14)

    if topic["top_centres"]:
        cs = topic["top_centres"]
        s = d.new_slide("Where It Happens", f"Service centres with the most of these exceptions in {latest:%B %Y}")
        d.bar_chart(s, MX, TOP, 8.4, BOTTOM - TOP, [c for c, _ in cs], [("Exceptions", [n for _, n in cs], "primary")],
                    horizontal=True, number_format="#,##0", gap=50)
        d.insight(s, MX + 8.7, TOP, CW - 8.7, BOTTOM - TOP,
                  [f"{cs[0][0]} recorded the most ({fmt_int(cs[0][1])}).",
                   "Service Managers of these centres should share what went wrong and what they changed."],
                  title="Reading the chart")

    s = d.new_slide("Group Discussion", "Real cases from our own data. What would you do?")
    scen = []
    for (centre, _), (wording, n) in zip(topic["top_centres"][:3], types[:3]):
        scen.append(f"{centre} logged '{wording}' exceptions in {latest:%B}. As the Service Manager, what is the first thing you "
                    "would check tomorrow morning, and who would you involve?")
    scen.append("A customer is in a hurry and the checklist isn't complete. How do you handle the pressure without breaking the control?")
    d.text(s, MX + 0.2, TOP + 0.1, CW - 0.4, BOTTOM - TOP - 0.2,
           [[(f"Scenario {i}:  ", {"bold": True, "color": "primary"}), (t, {})] for i, t in enumerate(scen[:4], 1)],
           size=16, spacing=1.15, space_after=16)

    s = d.new_slide("My Commitments", "Each participant writes down three actions for the next 30 days")
    for i in range(3):
        y = TOP + 0.3 + i * 1.6
        d.rect(s, MX, y, 0.7, 0.7, "primary", shape=MSO_SHAPE.OVAL)
        d.text(s, MX, y, 0.7, 0.7, str(i + 1), size=22, bold=True, color="white", align="c", anchor="m")
        d.rect(s, MX + 1.0, y + 0.62, CW - 1.0, 0.03, "line")
        d.text(s, MX + 1.0, y + 0.05, CW - 1.0, 0.5, ["Starting this week, I will…"], size=15, italic=True, color="muted")
    s = d.new_slide(numbered=False)
    d.rect(s, 0, 0, W, H, "primary")
    d.rect(s, W - 3.2, H - 2.6, 4.4, 4.4, "dark", shape=MSO_SHAPE.OVAL)
    d.text(s, 0, 2.55, W, 1.2, "Thank You", size=54, bold=True, color="white", align="c", anchor="m")
    d.text(s, 0, 3.75, W, 0.5, "Questions & discussion", size=16, italic=True, color="white", align="c")
    d.save(out_path)
    return out_path
