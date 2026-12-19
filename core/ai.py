"""AI analyst: answers questions about the saved QA history using the Anthropic API.

Privacy design
- Only aggregated figures and per-centre call-over history are sent: never account numbers,
  GL/account references, contact names or emails, ticket owners, or row-level register data.
- By default every service centre is sent as a code (SC-017). Codes are turned back into real
  names only on this computer, when the answer is shown.
- The exact text sent can be viewed on the AI page ("What the AI sees").
"""
import json
import os
import re
import urllib.error
import urllib.request

from . import analytics
from .models import AIQuestion, AISettings, Centre, CentreResult, ExceptionItem, FollowUp, Period, RegisterReport

API_URL = "https://api.anthropic.com/v1/messages"
MODELS = [("claude-sonnet-5-5", "Claude Sonnet 5.5 (recommended: fast, good value)"),
          ("claude-opus-5-5", "Claude Opus 5.5 (deepest analysis, slower and costlier)"),
          ("claude-haiku-5-5", "Claude Haiku 5.5 (fastest, cheapest)")]
WEEKS = 26
CODE_RE = re.compile(r"\bSC-(\d{3,5})\b")


class AIError(Exception):
    """A problem talking to the AI, explained in plain words."""


# ------------------------------------------------------------------ privacy
def code(centre_id):
    return f"SC-{centre_id:03d}"


def centre_label(centre, st):
    return centre.name if st.share_names else code(centre.id)


def decode(text, st=None):
    """Turn SC-017 codes back into real centre names (only ever done locally)."""
    if not text:
        return text
    names = dict(Centre.objects.values_list("id", "name"))
    return CODE_RE.sub(lambda m: names.get(int(m.group(1)), m.group(0)), text)


def decode_obj(obj):
    if isinstance(obj, str):
        return decode(obj)
    if isinstance(obj, list):
        return [decode_obj(x) for x in obj]
    if isinstance(obj, dict):
        return {k: decode_obj(v) for k, v in obj.items()}
    return obj


# ------------------------------------------------------------------ context
def _f(v):
    if v is None:
        return "-"
    return f"{int(v)}" if float(v).is_integer() else f"{v:.1f}"


def build_context(st=None, focus_period=None):
    """Compact, pseudonymised text snapshot of everything saved."""
    st = st or AISettings.get()
    periods = analytics.periods_asc()[-WEEKS:]
    lines = ["# QA DATA SNAPSHOT (Quality Assurance, Nigerian commercial bank)",
             "Service centres appear as " + ("their names." if st.share_names else "codes like SC-017. Always use the codes exactly as written."),
             ""]
    if periods:
        lines.append("## CALL-OVER ATTESTATION: weekly totals (oldest to newest)")
        lines.append("week_id | period | centres | compliant | compliance_% | defaulting | missed_days | exceptions | exceptions_pending")
        for i, p in enumerate(periods, 1):
            lines.append(f"W{i} | {p.label_long} | {p.total} | {p.compliant} | {p.rate} | {p.outstanding} | {_f(p.missed_days)} | "
                         f"{_f(p.exceptions_total)} | {_f(p.exceptions_pending)}")
        lines.append("")
        ids = [p.id for p in periods]
        idx = {pid: i for i, pid in enumerate(ids)}
        hist = {}
        for r in CentreResult.objects.filter(period_id__in=ids).select_related("centre"):
            row = hist.setdefault(r.centre_id, {"c": r.centre, "region": r.region or r.centre.region, "w": ["-"] * len(ids)})
            row["w"][idx[r.period_id]] = "." if r.compliant else _f(r.days_missed) + ("L" if r.late else "")
        lines.append("## CENTRE HISTORY: days of call-over missed per week, W1..W%d ('.' = fully compliant, '-' = not in that week's file)" % len(ids))
        lines.append("centre | region | " + " ".join(f"W{i}" for i in range(1, len(ids) + 1)))
        for row in sorted(hist.values(), key=lambda r: (r["region"], centre_label(r["c"], st))):
            lines.append(f"{centre_label(row['c'], st)} | {(row['region'] or '-').title()} | " + " ".join(row["w"]))
        lines.append("")
        cur, prev = periods[-1], periods[-2] if len(periods) > 1 else None
        regs = analytics.region_table(cur, prev)
        if regs:
            lines.append(f"## REGIONS in latest week ({cur.label_long})")
            lines.append("region | centres | defaulting | compliance_% | change_vs_previous_week_pts")
            for r in regs:
                lines.append(f"{r['region'].title()} | {r['total']} | {r['outstanding']} | {r['rate']} | {r['change'] if r['change'] is not None else '-'}")
            lines.append("")
        exc_rows = {}
        for p in periods[-4:]:
            for e in ExceptionItem.objects.filter(period=p):
                d = exc_rows.setdefault(e.exc_type or "Not specified", {})
                d[p.label] = d.get(p.label, 0) + e.count
        if exc_rows:
            labels = [p.label for p in periods[-4:]]
            lines.append("## CALL-OVER EXCEPTION TYPES, last %d weeks (counts)" % len(labels))
            lines.append("type | " + " | ".join(labels))
            for t, d in sorted(exc_rows.items(), key=lambda kv: -sum(kv[1].values())):
                lines.append(f"{t} | " + " | ".join(_f(d.get(lab, 0)) for lab in labels))
            lines.append("")
        from .reasons import analyse as _reasons
        rs = _reasons()
        if rs["explained"]:
            lines.append("## REASONS GIVEN FOR MISSED CALL-OVER (from Area Manager replies, last weeks)")
            lines.append(f"explained misses: {rs['explained']} of {rs['total_misses']}")
            lines.append("by reason: " + "; ".join(f"{r['name']} {r['count']}" for r in rs["reasons"]))
            lines.append("by kind: " + "; ".join(f"{rs['kinds'][k]} {v} ({rs['share'][k]}%)" for k, v in rs["by_kind"].items() if v))
            lines.append("")
        fus = FollowUp.objects.filter(period=cur)
        if fus.exists():
            lines.append(f"## FOLLOW-UP EMAILS for {cur.label_long}")
            for lv in sorted(set(fus.values_list("level_name", flat=True))):
                lines.append(f"{lv}: {fus.filter(level_name=lv).count()}")
            for stt, lab in FollowUp.STATUSES:
                n = fus.filter(status=stt).count()
                if n:
                    lines.append(f"status {lab}: {n}")
            lines.append("")

    regs_all = list(RegisterReport.objects.order_by("report_type", "-end"))
    seen = {}
    for rr in regs_all:
        seen.setdefault(rr.report_type, [])
        if len(seen[rr.report_type]) < 3:
            seen[rr.report_type].append(rr)
    if seen:
        lines.append("## OTHER QA REPORTS (aggregates only; latest up to 3 per type)")
        cid = {c.name.upper(): c for c in Centre.objects.all()}
        for reports in seen.values():
            for rr in reports:
                s = rr.summary
                lb = s.get("labels", {})
                lines.append(f"### {rr.type_name} | {rr.label_long}")
                lines.append(f"total {s.get('unit', 'item')}s: {_f(s.get('total'))}"
                             + (f"; {lb.get('open', 'open')}: {_f(s.get('open'))}; {lb.get('closed', 'closed')}: {_f(s.get('closed'))}; "
                                f"{lb.get('rate', 'closure rate')}: {s.get('closure_rate')}%" if s.get("status_known") else ""))
                if s.get("extra_total"):
                    lines.append(f"{s.get('count_label')}: {_f(s['extra_total'])}")
                if s.get("by_severity"):
                    lines.append("by risk rating: " + "; ".join(f"{r['name']} {_f(r['count'])} (open {_f(r['open'])})" for r in s["by_severity"]))
                if s.get("by_category"):
                    lines.append("by type: " + "; ".join(f"{r['name']} {_f(r['count'])} (open {_f(r['open'])})" for r in s["by_category"][:10]))
                if s.get("by_region"):
                    lines.append("by region: " + "; ".join(f"{r['name'].title()} {_f(r['count'])} (open {_f(r['open'])})" for r in s["by_region"]))
                if s.get("top_centres"):
                    def lab(name):
                        c = cid.get(name.upper())
                        return centre_label(c, st) if c else ("a centre" if not st.share_names else name)
                    lines.append("top centres: " + "; ".join(f"{lab(r['name'])} {_f(r['count'])} (open {_f(r['open'])})" for r in s["top_centres"][:10]))
                if s.get("by_currency") and st.share_amounts:
                    lines.append("value by currency: " + "; ".join(f"{c['currency']} total {c['total']:,.0f}, open {c['open']:,.0f}" for c in s["by_currency"]))
                if s.get("ageing"):
                    lines.append("ageing: " + "; ".join(f"{b['label']} {_f(b['count'])}" for b in s["ageing"]))
        lines.append("")
    if focus_period is not None:
        lines.append(f"## FOCUS: the user is looking at {focus_period}")
    return "\n".join(lines)


SYSTEM = """You are the QA analyst assistant inside "QA Command Centre", an internal tool used by the Head of Quality Assurance at a Nigerian commercial bank.
You answer questions about call-over attestation compliance and other QA reports using ONLY the data snapshot below.

Rules:
- Use exact figures from the data. Never invent numbers, centres, causes or events. If the data can't answer, say so plainly and say what data would be needed.
- Refer to service centres exactly as they appear in the data (codes like SC-017 are shown to the user as real names automatically).
- Be concise and practical: lead with the direct answer, then the key supporting facts, then (if useful) one or two recommended actions.
- Plain English for a senior banking audience. Use short paragraphs, "- " bullets, or a small markdown table when it genuinely helps. No headings.
- A "streak" means consecutive weeks with missed call-over (numbers in the CENTRE HISTORY row; '.' breaks a streak, '-' is ignored).
- If a chart would genuinely help, add ONE chart at the very end, exactly in this form (valid JSON, max 15 labels):
<chart>{"type": "bar" or "line", "title": "...", "labels": ["..."], "series": [{"name": "...", "data": [numbers]}]}</chart>

DATA SNAPSHOT
"""


# --------------------------------------------------------------------- API
def _mock_reply(messages, context):
    """Offline stand-in used for testing (QACC_AI_MOCK=1). Builds a plausible answer from the snapshot."""
    weeks = [l for l in context.splitlines() if re.match(r"^W\d+ \|", l)]
    last = weeks[-1].split(" | ") if weeks else None
    q = messages[-1]["content"][:120]
    if last is None:
        return "There is no call-over data saved yet, so I can't answer that.", 50, 20
    text = (f"(Test mode) For {last[1]}, compliance was {last[4]}% with {last[5]} defaulting centres and {last[6]} missed days.\n\n"
            f"- Your question was: “{q}”\n- SC-001 and SC-002 are shown here to prove codes are turned back into names.\n\n"
            "| Week | Compliance % |\n|---|---|\n" + "\n".join(f"| {w.split(' | ')[1]} | {w.split(' | ')[4]} |" for w in weeks[-4:]) +
            '\n<chart>{"type": "line", "title": "Compliance rate by week", "labels": ' +
            json.dumps([w.split(" | ")[1].split(" 20")[0] for w in weeks]) + ', "series": [{"name": "Compliance %", "data": ' +
            json.dumps([float(w.split(" | ")[4]) for w in weeks]) + "}]}</chart>")
    return text, len(context) // 4, len(text) // 4


def call(messages, context, st=None, max_tokens=1500):
    st = st or AISettings.get()
    if os.environ.get("QACC_AI_MOCK") == "1":
        return _mock_reply(messages, context)
    if not st.enabled:
        raise AIError("The AI analyst is switched off. Add an API key in AI settings to turn it on.")
    body = json.dumps({"model": st.model, "max_tokens": max_tokens, "system": SYSTEM + context,
                       "messages": messages}).encode("utf-8")
    req = urllib.request.Request(API_URL, data=body, method="POST", headers={
        "x-api-key": st.api_key.strip(), "anthropic-version": "2023-06-01", "content-type": "application/json"})
    try:
        with urllib.request.urlopen(req, timeout=120) as resp:
            data = json.load(resp)
    except urllib.error.HTTPError as exc:
        detail = ""
        try:
            detail = json.load(exc).get("error", {}).get("message", "")
        except Exception:
            pass
        msg = {401: "The API key was rejected. Check it in AI settings.",
               403: "This API key isn't allowed to use that model.",
               404: "The selected AI model wasn't found. Pick another model in AI settings.",
               429: "Too many requests or the usage limit was reached. Wait a minute and try again.",
               529: "The AI service is busy right now. Try again in a minute."}.get(exc.code, f"The AI service returned an error ({exc.code}).")
        raise AIError(msg + (f"\n\nDetails: {detail}" if detail else ""))
    except urllib.error.URLError as exc:
        raise AIError("Couldn't reach the AI service. This computer may be offline, or the bank network may block "
                      f"api.anthropic.com (ask IT to allow it).\n\nDetails: {exc.reason}")
    except TimeoutError:
        raise AIError("The AI took too long to answer. Try again, or ask a shorter question.")
    text = "".join(b.get("text", "") for b in data.get("content", []) if b.get("type") == "text")
    usage = data.get("usage", {})
    return text, usage.get("input_tokens", 0), usage.get("output_tokens", 0)


def split_chart(text):
    m = re.search(r"<chart>(.*?)</chart>", text, flags=re.S)
    if not m:
        return text.strip(), None
    chart = None
    try:
        chart = json.loads(m.group(1))
        if not isinstance(chart.get("labels"), list) or not isinstance(chart.get("series"), list):
            chart = None
    except (ValueError, AttributeError):
        chart = None
    return (text[:m.start()] + text[m.end():]).strip(), chart


# ---------------------------------------------------------------- features
def current_thread():
    last = AIQuestion.objects.order_by("-created").first()
    return last.thread if last else 1


def ask(question, thread=None):
    st = AISettings.get()
    thread = thread or current_thread()
    prior = list(AIQuestion.objects.filter(thread=thread, error="").order_by("-created")[:4])[::-1]
    messages = []
    for q in prior:
        messages += [{"role": "user", "content": q.question}, {"role": "assistant", "content": q.answer or "(no answer)"}]
    messages.append({"role": "user", "content": question})
    rec = AIQuestion(thread=thread, question=question, model=st.model)
    try:
        text, tin, tout = call(messages, build_context(st), st)
        answer, chart = split_chart(text)
        rec.answer, rec.chart, rec.tokens_in, rec.tokens_out = answer, chart, tin, tout
    except AIError as exc:
        rec.error = str(exc)
    rec.save()
    return rec


COMMENTARY_CALLOVER = ("Write the executive commentary for the call-over attestation report for {period} (the most recent week "
                       "unless stated). Audience: senior management. 130–180 words, 2 short paragraphs, plain text, no bullets, no "
                       "headings, no greeting. Cover: overall compliance vs the previous week and the recent trend; persistent "
                       "defaulters (streaks) and the weakest region; pending exceptions; one clear recommended action. Use exact figures.")
COMMENTARY_REGISTER = ("Write the executive commentary for the {name} for {period}. Audience: senior management. 110–160 words, "
                       "plain text, no bullets, no headings, no greeting. Cover the overall position, what is still open and how "
                       "serious it is, where it is concentrated, the change vs the previous report of the same type if available, "
                       "and one clear recommended action. Use exact figures.")


def commentary(obj):
    st = AISettings.get()
    if isinstance(obj, Period):
        prompt = COMMENTARY_CALLOVER.format(period=obj.label_long)
    else:
        prompt = COMMENTARY_REGISTER.format(name=obj.type_name, period=obj.label_long)
    text, _, _ = call([{"role": "user", "content": prompt}], build_context(st, focus_period=obj.label_long), st, max_tokens=700)
    text, _ = split_chart(text)
    return decode(text)


def test_connection():
    st = AISettings.get()
    text, tin, tout = call([{"role": "user", "content": "Reply with exactly: OK"}], "(no data needed for this test)", st, max_tokens=10)
    return text.strip()


# --------------------------------------------------------------- rendering
def render_markdown(text):
    """Tiny, safe markdown: paragraphs, - bullets, **bold**, pipe tables. Everything is HTML-escaped first."""
    import html
    blocks, kind, cur = [], None, []

    def push():
        if cur:
            blocks.append((kind, list(cur)))

    for raw in (text or "").splitlines():
        s = re.sub(r"\*\*(.+?)\*\*", r"<b>\1</b>", html.escape(raw.strip()))
        if not s:
            push(); kind, cur = None, []
            continue
        k = "table" if s.startswith("|") else "bullet" if re.match(r"^[-*•]\s+", s) else "para"
        if k != kind:
            push(); kind, cur = k, []
        cur.append(re.sub(r"^[-*•]\s+", "", s) if k == "bullet" else s)
    push()
    out = []
    for kind, lines in blocks:
        if kind == "para":
            out.append("<p>" + "<br>".join(lines) + "</p>")
        elif kind == "bullet":
            out.append("<ul>" + "".join(f"<li>{x}</li>" for x in lines) + "</ul>")
        else:
            rows = [[c.strip() for c in r.strip("|").split("|")] for r in lines
                    if not re.fullmatch(r"[|:\-\s]+", r)]
            if rows:
                head = "".join(f"<th>{c}</th>" for c in rows[0])
                body = "".join("<tr>" + "".join(f"<td>{c}</td>" for c in r) + "</tr>" for r in rows[1:])
                out.append(f'<div class="table-wrap"><table class="ai-table"><thead><tr>{head}</tr></thead>'
                           f"<tbody>{body}</tbody></table></div>")
    return "".join(out)
