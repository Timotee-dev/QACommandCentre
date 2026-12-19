"""The Monday brief: one page with everything she needs before her first meeting."""
from . import analytics, automation, followups, reasons, scorecard
from .emailing import FONT, MAROON, RED, esc, table_html, wrap_html
from .models import FollowUp


def _fmt(v):
    if v is None:
        return "—"
    return f"{int(v):,}" if float(v).is_integer() else f"{v:,.1f}"


def build(period=None):
    periods = analytics.periods_asc()
    if not periods:
        return None
    cur = period or periods[-1]
    idx = next(i for i, p in enumerate(periods) if p.id == cur.id)
    prev = periods[idx - 1] if idx else None
    upto = periods[:idx + 1]
    hist = analytics.results_by_centre(upto)

    numbers = [
        ("Compliance", f"{cur.rate}%", analytics.delta(cur, prev, "rate", "up", "{:+g} pts")),
        ("Defaulting centres", _fmt(cur.outstanding), analytics.delta(cur, prev, "outstanding", "down")),
        ("Missed days", _fmt(cur.missed_days), analytics.delta(cur, prev, "missed_days", "down")),
        ("Pending exceptions", _fmt(cur.exceptions_pending), analytics.delta(cur, prev, "exceptions_pending", "down")),
    ]
    problems = []
    for r in cur.results.filter(compliant=False).select_related("centre"):
        s = analytics.streak(hist.get(r.centre_id, {}), upto)
        problems.append({"centre": r.centre, "days": r.days_missed, "streak": s, "tier": r.tier,
                         "region": (r.region or "").title(), "reason": r.reason})
    problems.sort(key=lambda x: (-x["streak"], -x["days"], x["centre"].name))
    problems = problems[:5]

    fo = followups.open_overview()
    overdue_fus = [f for f in FollowUp.objects.filter(status="sent").select_related("period") if followups.is_overdue(f)]
    rems = [r for r in automation.reminders_overview() if r["css"] in ("bad", "warn")]
    months = scorecard.available_months()
    sc = scorecard.compute(months[0]) if months else None
    bottom = sc["rows"][-3:][::-1] if sc and sc["rows"] else []
    from .views import latest_registers
    others = latest_registers()
    why = reasons.week_summary(cur)

    # one suggested action, most urgent first
    action = None
    escal = [p for p in problems if p["streak"] >= 3]
    if escal:
        action = (f"Escalate {escal[0]['centre'].name} ({escal[0]['region'] or 'no region'}) to the Regional Manager. "
                  f"It has missed call-over {escal[0]['streak']} weeks in a row.")
    elif cur.outstanding and not cur.followups.exists():
        action = f"Send this week's follow-up emails: {cur.outstanding} centres defaulted and none have been drafted yet."
    elif overdue_fus:
        action = f"Chase {len(overdue_fus)} Area Manager{'s' if len(overdue_fus) != 1 else ''} who haven't replied to follow-ups."
    elif rems:
        action = f"Prepare the {rems[0]['r'].name.lower()} ({rems[0]['state'].lower()})."
    elif why["kinds"].get("system", 0) >= max(2, why["explained"] / 2):
        action = "Most explained misses this week were system-related. Share the centre list with IT / Operations."
    else:
        action = "No urgent action. Use the time for a spot-check visit to the lowest-scoring centre."
    return {"cur": cur, "prev": prev, "numbers": numbers, "problems": problems, "fo": fo, "overdue_fus": overdue_fus,
            "reminders": rems, "scorecard": sc, "bottom": bottom, "others": others, "why": why,
            "kind_labels": reasons.KIND_LABELS, "action": action, "summary": cur.ai_summary or cur.narrative}


def email(b):
    cur = b["cur"]
    cells = "".join(
        f'<td style="padding:10px 14px;border:1px solid #E3E3E3;background:#FAFAFA;font-family:{FONT}">'
        f'<div style="font-size:11px;color:#6B6B6B">{esc(n)}</div><div style="font-size:22px;font-weight:bold;color:{MAROON}">{esc(v)}</div>'
        f'<div style="font-size:11px;color:{"#2E7D32" if d and d.get("good") else RED if d and d.get("good") is False else "#6B6B6B"}">'
        f'{esc(d["text"]) if d else ""}</div></td>' for n, v, d in b["numbers"])
    parts = [f'<div style="background:{RED};color:#fff;padding:14px 18px;font-size:17px;font-weight:bold;font-family:{FONT}">'
             f'Monday brief · call-over week {esc(cur.label_long)}</div><div style="height:10px"></div>',
             f'<div style="border-left:4px solid {MAROON};padding:6px 12px;margin:0 0 12px;background:#FBEAEA">'
             f'<b>Do this first:</b> {esc(b["action"])}</div>',
             f'<table cellspacing="0" cellpadding="0" style="border-collapse:collapse;margin:0 0 12px"><tr>{cells}</tr></table>',
             f'<p style="margin:0 0 12px">{esc(b["summary"])}</p>']
    if b["problems"]:
        parts.append(f'<p style="margin:12px 0 4px;font-weight:bold;color:{MAROON}">Top problem centres</p>')
        parts.append(table_html(["Centre", "Region", "Days", "Weeks in a row", "Reason given"],
                                [[p["centre"].name, p["region"], _fmt(p["days"]), p["streak"], p["reason"] or "—"] for p in b["problems"]],
                                ["left", "left", "center", "center", "left"]))
    todo = []
    if b["fo"]["to_send"]:
        todo.append(f"{b['fo']['to_send']} follow-up email(s) to send")
    if b["fo"]["overdue"]:
        todo.append(f"{b['fo']['overdue']} follow-up(s) overdue for a reply")
    for r in b["reminders"]:
        todo.append(f"{r['r'].name}: {r['state']}")
    if todo:
        parts.append(f'<p style="margin:12px 0 4px;font-weight:bold;color:{MAROON}">Outstanding</p><ul style="margin:0 0 10px">'
                     + "".join(f"<li>{esc(t)}</li>" for t in todo) + "</ul>")
    if b["bottom"]:
        parts.append(f'<p style="margin:12px 0 4px;font-weight:bold;color:{MAROON}">Lowest scorecard ({esc(b["scorecard"]["label"])})</p>'
                     + "<ul style='margin:0 0 10px'>" + "".join(f"<li>{esc(r['centre'].name)}: {r['score']} ({r['grade']})</li>" for r in b["bottom"]) + "</ul>")
    html = wrap_html("".join(parts))
    text = f"Monday brief – {cur.label_long}\n\nDo this first: {b['action']}\n\n{b['summary']}"
    return {"subject": f"Monday brief – call-over {cur.label_long}", "html": html, "text": text}
