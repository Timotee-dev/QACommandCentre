"""Escalation ladder: one email per Area Manager covering all their defaulting centres.
Level = how many weeks in a row the worst centre in the email has missed call-over."""
import datetime as dt

from django.utils import timezone

from callover.analysis import fmt_dates
from callover.config import load_config

from . import analytics
from .contacts import ContactBook
from .emailing import FONT, MAROON, RED, esc, join_emails, paragraph, table_html, wrap_html
from .models import FollowUp


def levels(cfg=None):
    cfg = cfg or load_config()
    lv = cfg.get("followup", {}).get("levels", [])
    return sorted(lv, key=lambda x: x["min_streak"])


def level_for(streak, lv):
    chosen = lv[0]
    for item in lv:
        if streak >= item["min_streak"]:
            chosen = item
    return chosen


def add_working_days(start, n):
    d = start
    while n > 0:
        d += dt.timedelta(days=1)
        if d.weekday() < 5:
            n -= 1
    return d


def is_overdue(fu, cfg=None):
    if fu.status != "sent" or not fu.sent_at:
        return False
    cfg = cfg or load_config()
    n = int(cfg.get("followup", {}).get("response_working_days", 3))
    return timezone.localdate() > add_working_days(timezone.localtime(fu.sent_at).date(), n)


def _body(fu_centres, contact_name, lvl, period, cfg):
    days = cfg.get("followup", {}).get("response_working_days", 3)
    msg = lvl["message"].format(period=period.label_long, days=days)
    rows = [[c["name"], c["region"], c["days"], c["dates"] or "—", c["streak"]] for c in fu_centres]
    colour = {1: "#B26A00", 2: RED, 3: MAROON}.get(lvl["level"], RED)
    html = wrap_html(
        f'<div style="border-left:4px solid {colour};padding:4px 0 4px 12px;margin-bottom:14px;font-family:{FONT}">'
        f'<b style="color:{colour}">{esc(lvl["name"].upper())}</b> · Call-over attestation · {esc(period.label_long)}</div>'
        + paragraph(f"Dear {contact_name or 'Sir/Madam'},")
        + paragraph(msg)
        + table_html(["Service Centre", "Region", "Days Missed", "Missed Dates", "Weeks in a row"], rows,
                     ["left", "left", "center", "left", "center"],
                     lambda i, j, v: "color:#C0272D;font-weight:bold" if j == 4 and isinstance(v, int) and v >= 2 else "")
        + paragraph("Thank you for your prompt attention to this.")
        + paragraph(cfg.get("followup", {}).get("sign_off", "Kind regards,\nQuality Assurance Unit"))
    )
    text = "\n".join([f"Dear {contact_name or 'Sir/Madam'},", "", msg, ""]
                     + [f"- {c['name']} ({c['region']}): {c['days']} day(s) missed"
                        + (f" on {c['dates']}" if c["dates"] else "") + f"; {c['streak']} week(s) in a row" for c in fu_centres]
                     + ["", "Thank you for your prompt attention to this.", "",
                        cfg.get("followup", {}).get("sign_off", "")])
    return html, text


def defaulters(period):
    periods = analytics.periods_asc()
    idx = next((i for i, p in enumerate(periods) if p.id == period.id), len(periods) - 1)
    upto = periods[:idx + 1]
    hist = analytics.results_by_centre(upto)
    out = []
    for r in period.results.filter(compliant=False).select_related("centre").order_by("-days_missed", "centre__name"):
        n = r.days_missed
        out.append({"centre": r.centre, "region": r.region, "name": r.centre.name,
                    "days": int(n) if float(n).is_integer() else n,
                    "dates": fmt_dates(dt.date.fromisoformat(d) for d in r.missed_dates),
                    "streak": max(1, analytics.streak(hist.get(r.centre_id, {}), upto))})
    return out


def generate(period, regenerate=False):
    """Create draft follow-ups for a period. Existing sent/responded ones are never touched."""
    cfg = load_config()
    lv = levels(cfg)
    if not lv:
        return 0, []
    if regenerate:
        period.followups.filter(status="draft").delete()
    done_contacts = set(period.followups.exclude(contact=None).values_list("contact_id", flat=True))
    book = ContactBook()
    groups, missing = {}, []
    for d in defaulters(period):
        contact = book.find(d["centre"], d["region"])
        if contact is None:
            missing.append(d)
            continue
        groups.setdefault(contact.id, (contact, []))[1].append(d)
    always = cfg.get("followup", {}).get("always_cc", "")
    made = 0
    for cid, (contact, items) in groups.items():
        if cid in done_contacts:
            continue
        worst = max(i["streak"] for i in items)
        lvl = level_for(worst, lv)
        items.sort(key=lambda i: (-i["streak"], -i["days"], i["name"]))
        rows = [{"name": i["name"], "region": (i["region"] or "").title(), "days": i["days"], "dates": i["dates"],
                 "streak": i["streak"]} for i in items]
        html, text = _body(rows, contact.name, lvl, period, cfg)
        cc = join_emails(contact.cc if lvl["level"] >= 2 else "",
                         contact.escalate_to if lvl["level"] >= 3 else "", always)
        FollowUp.objects.create(
            period=period, contact=contact, recipient=contact.name or contact.label, to=contact.email, cc=cc,
            level=lvl["level"], level_name=lvl["name"],
            subject=lvl["subject"].format(period=period.label_long), body_html=html, body_text=text, centres=rows)
        made += 1
    return made, missing


def summary(period):
    cfg = load_config()
    fus = list(period.followups.select_related("contact"))
    for f in fus:
        f.overdue = is_overdue(f, cfg)
    return fus, {
        "draft": sum(f.status == "draft" for f in fus),
        "sent": sum(f.status == "sent" for f in fus),
        "overdue": sum(f.overdue for f in fus),
        "done": sum(f.status in ("responded", "resolved") for f in fus),
        "total": len(fus),
    }


def open_overview():
    """Across all weeks: follow-ups still needing action (for the dashboard)."""
    cfg = load_config()
    pending = list(FollowUp.objects.filter(status__in=["draft", "sent"]).select_related("period"))
    return {"to_send": sum(f.status == "draft" for f in pending),
            "awaiting": sum(f.status == "sent" for f in pending),
            "overdue": sum(is_overdue(f, cfg) for f in pending)}
