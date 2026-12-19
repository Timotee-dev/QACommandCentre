"""Call-over attestation memo (.docx) and the colour-coded email summary, built from saved history."""
import datetime as dt
import io

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

from callover.analysis import fmt_dates, plural
from callover.config import load_config

from . import analytics
from .emailing import FONT, MAROON, RED, esc, paragraph, table_html, wrap_html
from .models import ExceptionItem


def _num(v):
    if v is None:
        return "—"
    return f"{int(v):,}" if float(v).is_integer() else f"{v:,.1f}"


def period_facts(period):
    """Everything the memo/email need, from the database."""
    periods = analytics.periods_asc()
    idx = next((i for i, p in enumerate(periods) if p.id == period.id), len(periods) - 1)
    upto = periods[:idx + 1]
    prev = upto[-2] if len(upto) > 1 else None
    hist = analytics.results_by_centre(upto)
    outs = []
    for r in period.results.filter(compliant=False).select_related("centre").order_by("-days_missed", "centre__name"):
        outs.append({"name": r.centre.name, "region": (r.region or "").title(), "days": r.days_missed, "tier": r.tier,
                     "dates": fmt_dates(dt.date.fromisoformat(d) for d in r.missed_dates),
                     "streak": analytics.streak(hist.get(r.centre_id, {}), upto)})
    comp = [{"name": r.centre.name, "late": r.late}
            for r in period.results.filter(compliant=True).select_related("centre").order_by("centre__name")]
    tiers = {}
    for o in outs:
        tiers[o["tier"]] = tiers.get(o["tier"], 0) + 1
    return {
        "p": period, "prev": prev, "outs": outs, "comp": comp, "tiers": tiers,
        "regions": analytics.region_table(period, prev),
        "repeat": [o for o in outs if o["streak"] >= 2],
        "exc_types": analytics.top_exception_types(period, 8),
        "exc_centres": ExceptionItem.objects.filter(period=period).values("centre").distinct().count(),
    }


def recommendations(f):
    p, recs = f["p"], []
    worst_tier = next(iter(sorted(f["tiers"], key=lambda t: {"Critical": 0, "High": 1}.get(t, 2))), None)
    if f["outs"]:
        crit = [o["name"] for o in f["outs"] if o["tier"] == worst_tier]
        recs.append(f"Area Managers of the {plural(len(crit), 'centre')} in the {worst_tier} tier "
                    f"({', '.join(crit[:6])}{'…' if len(crit) > 6 else ''}) should ensure all outstanding call-over "
                    "is completed immediately and confirm in writing.")
    if f["repeat"]:
        recs.append(f"{plural(len(f['repeat']), 'centre')} have missed call-over for two or more consecutive weeks "
                    f"({', '.join(o['name'] for o in f['repeat'][:6])}{'…' if len(f['repeat']) > 6 else ''}). "
                    "These should be escalated to the respective Regional Managers.")
    if f["regions"]:
        low = f["regions"][-1]
        if low["outstanding"]:
            recs.append(f"{low['region'].title()} region recorded the lowest compliance ({low['rate']}%). "
                        "A focused review with the Regional Manager is recommended.")
    if p.exceptions_pending:
        recs.append(f"{_num(p.exceptions_pending)} exception(s) remain pending and should be resolved, with evidence, "
                    "before the next review.")
    if not recs:
        recs.append("Maintain the current level of compliance. No corrective action is required this period.")
    return recs


# ===================================================================== memo
def _shade(cell, hex_color):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_color)
    tcPr.append(shd)


def _run(par, text, size=10.5, bold=False, color=None, italic=False, font="Century Gothic"):
    r = par.add_run(text)
    r.font.name = font
    r.element.rPr.rFonts.set(qn("w:eastAsia"), font)
    r.font.size = Pt(size)
    r.bold, r.italic = bold, italic
    if color:
        r.font.color.rgb = RGBColor.from_string(color)
    return r


def build_memo(period):
    cfg = load_config()
    m = cfg.get("memo", {})
    navy = m.get("header_color", "1F3864")
    font = cfg.get("font", "Century Gothic")
    f = period_facts(period)
    p = period

    doc = Document()
    for s in doc.sections:
        s.top_margin = s.bottom_margin = Cm(2)
        s.left_margin = s.right_margin = Cm(2.2)
    st = doc.styles["Normal"]
    st.font.name, st.font.size = font, Pt(10.5)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), font)
    st.paragraph_format.space_after = Pt(6)

    def para(text="", **kw):
        par = doc.add_paragraph()
        if text:
            _run(par, text, font=font, **kw)
        return par

    def heading(n, text):
        par = doc.add_paragraph()
        par.paragraph_format.space_before = Pt(12)
        par.paragraph_format.space_after = Pt(4)
        _run(par, f"{n}. {text.upper()}" if n else text.upper(), size=11.5, bold=True, color=navy, font=font)
        return par

    def table(headers, rows, widths=None, align=None):
        t = doc.add_table(rows=1, cols=len(headers))
        t.style = "Table Grid"
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        for i, h in enumerate(headers):
            c = t.rows[0].cells[i]
            _shade(c, navy)
            c.paragraphs[0].text = ""
            _run(c.paragraphs[0], h, size=9.5, bold=True, color="FFFFFF", font=font)
        for ri, row in enumerate(rows):
            cells = t.add_row().cells
            for i, v in enumerate(row):
                cells[i].paragraphs[0].text = ""
                _run(cells[i].paragraphs[0], str(v), size=9.5, font=font)
                if align and align[i] == "c":
                    cells[i].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                if ri % 2:
                    _shade(cells[i], "F2F4F8")
        if widths:
            for row in t.rows:
                for i, w in enumerate(widths):
                    row.cells[i].width = Cm(w)
        doc.add_paragraph().paragraph_format.space_after = Pt(2)
        return t

    # ---- header
    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.LEFT
    _run(title, cfg.get("organisation", "").upper(), size=10, bold=True, color="6B6B6B", font=font)
    t2 = doc.add_paragraph()
    _run(t2, "INTERNAL MEMO", size=20, bold=True, color=navy, font=font)
    ref = f"{m.get('ref_prefix', 'OPS-DIV/CALLOVER')}/{p.end:%b}/{p.end:%Y}".upper()
    head = doc.add_table(rows=0, cols=2)
    head.autofit = False
    for k, v in [("TO", m.get("to", "")), ("FROM", m.get("from", "")), ("CC", m.get("cc", "")),
                 ("DATE", f"{dt.date.today():%d %B %Y}"), ("REF", ref),
                 ("SUBJECT", f"CALL-OVER ATTESTATION COMPLIANCE REPORT – {p.label_long.upper()}")]:
        cells = head.add_row().cells
        cells[0].width, cells[1].width = Cm(3), Cm(13.5)
        _run(cells[0].paragraphs[0], k + ":", bold=True, color=navy, font=font)
        _run(cells[1].paragraphs[0], v, bold=(k == "SUBJECT"), font=font)
    head.columns[0].width, head.columns[1].width = Cm(3), Cm(13.5)
    rule = doc.add_paragraph()
    pPr = rule._p.get_or_add_pPr()
    bdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    for a, v in (("w:val", "single"), ("w:sz", "12"), ("w:space", "1"), ("w:color", navy)):
        bottom.set(qn(a), v)
    bdr.append(bottom)
    pPr.append(bdr)

    # ---- 1-8
    heading(1, "Purpose")
    para(f"This memo reports the status of call-over attestation across service centres for the period "
         f"{p.label_long}, highlights centres with outstanding returns, and recommends corrective action.")
    heading(2, "Scope and Period")
    para(f"The review covered {plural(p.total, 'service centre')} for the period {p.label_long}, based on "
         f"call-over records in '{p.source_name}'." + (f" {plural(len(p.late_centres), 'centre')} that submitted "
                                                       f"late {'was' if len(p.late_centres) == 1 else 'were'} "
                                                       "treated as compliant." if p.late_centres else ""))
    heading(3, "Summary of Findings")
    table(["Measure", "Result"], [
        ["Service centres reviewed", _num(p.total)],
        ["Centres with 100% compliance", f"{_num(p.compliant)} ({p.rate}%)"],
        ["Centres with outstanding returns", _num(p.outstanding)],
        ["Working days not called over", _num(p.missed_days)],
        ["Exceptions logged", _num(p.exceptions_total)],
        ["Exceptions pending", _num(p.exceptions_pending)],
    ], widths=[10, 6.5])
    heading(4, "Compliance Status")
    for chunk in (p.ai_summary or p.narrative).split("\n\n"):
        if chunk.strip():
            para(chunk.strip())
    if f["tiers"]:
        rules = sorted(cfg["severity_tiers"], key=lambda t: -t["min_days"])
        table(["Severity tier", "Rule", "Centres"],
              [[t["name"], f"{t['min_days']}+ days missed" if i == 0 else f"{t['min_days']}+ days",
                f["tiers"].get(t["name"], 0)] for i, t in enumerate(rules)], widths=[5, 7, 4.5], align="llc")
    heading(5, "Outstanding Call-Over Returns")
    if f["outs"]:
        para("The centres with the most missed call-over days are listed below. The full list is in Appendix A.")
        table(["S/N", "Service Centre", "Region", "Days", "Tier"],
              [[i, o["name"], o["region"], _num(o["days"]), o["tier"]] for i, o in enumerate(f["outs"][:10], 1)],
              widths=[1.2, 6, 4, 2, 3.3], align="cllcc")
    else:
        para("No centre had outstanding call-over returns for the period.")
    heading(6, "Exceptions")
    if p.exceptions_total is not None:
        para(f"{plural(p.exceptions_total, 'exception')} were logged across {plural(f['exc_centres'], 'centre')}"
             + (f", of which {_num(p.exceptions_pending)} remain pending." if p.exceptions_pending is not None else "."))
        if f["exc_types"]:
            table(["Exception type", "Count"], [[t, _num(n)] for t, n in f["exc_types"]], widths=[13, 3.5], align="lc")
    else:
        para("No exception records were included for this period.")
    heading(7, "Recommendations")
    for r in recommendations(f):
        par = doc.add_paragraph(style="List Bullet")
        _run(par, r, font=font)
    heading(8, "Conclusion")
    para(f"Overall call-over compliance for {p.label_long} stands at {p.rate}%. Quality Assurance will continue to "
         "monitor outstanding centres and report progress in the next review.")
    doc.add_paragraph()
    sig = doc.add_paragraph()
    _run(sig, (m.get("signatory_name") or "_________________________") + "\n", bold=True, font=font)
    _run(sig, m.get("signatory_title", ""), font=font)

    # ---- appendices
    doc.add_page_break()
    heading(None, "Appendix A – Outstanding Call-Over Returns")
    if f["outs"]:
        table(["S/N", "Service Centre", "Region", "Days", "Missed Dates", "Tier"],
              [[i, o["name"], o["region"], _num(o["days"]), o["dates"] or "—", o["tier"]] for i, o in enumerate(f["outs"], 1)],
              widths=[1.1, 4.8, 3.2, 1.4, 3.8, 2.2], align="clllcl")
    else:
        para("None.")
    heading(None, "Appendix B – Centres with 100% Compliance")
    comp = f["comp"]
    if comp:
        rows = []
        per_col = -(-len(comp) // 3)
        cols = [comp[i:i + per_col] for i in range(0, len(comp), per_col)]
        for r in range(per_col):
            rows.append([(cols[c][r]["name"] + (" *" if cols[c][r]["late"] else "")) if c < len(cols) and r < len(cols[c]) else ""
                         for c in range(3)])
        table(["Service Centre", "Service Centre", "Service Centre"], rows, widths=[5.5, 5.5, 5.5])
        if any(c["late"] for c in comp):
            para("* Submitted late and moved from Outstanding.", size=9, italic=True, color="6B6B6B")
    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue(), f"Call-Over Attestation Memo - {p.label}.docx"


# ============================================================ email summary
def summary_email(period):
    cfg = load_config()
    es = cfg.get("email_summary", {})
    f = period_facts(period)
    p = period
    rate_color = "#2E7D32" if p.rate >= 90 else "#B26A00" if p.rate >= 75 else RED
    kpis = [("Centres reviewed", _num(p.total), MAROON), ("100% compliant", f"{_num(p.compliant)}", "#2E7D32"),
            ("Compliance rate", f"{p.rate}%", rate_color), ("Defaulting", _num(p.outstanding), RED),
            ("Missed days", _num(p.missed_days), MAROON)]
    if p.exceptions_pending is not None:
        kpis.append(("Pending exceptions", _num(p.exceptions_pending), "#B26A00"))
    cells = "".join(
        f'<td style="padding:10px 14px;border:1px solid #E3E3E3;background:#FAFAFA;font-family:{FONT}">'
        f'<div style="font-size:11px;color:#6B6B6B">{esc(k)}</div>'
        f'<div style="font-size:22px;font-weight:bold;color:{c}">{esc(v)}</div></td>' for k, v, c in kpis)
    tier_css = {"Critical": f"background:{MAROON};color:#fff;font-weight:bold",
                "High": f"background:#FBEAEA;color:{RED};font-weight:bold"}
    parts = [
        f'<div style="background:{RED};color:#fff;padding:14px 18px;font-size:16px;font-weight:bold;font-family:{FONT}">'
        f"Call-Over Attestation Summary · {esc(p.label_long)}</div>",
        '<div style="height:12px"></div>',
        paragraph("Dear All,"),
        paragraph(es.get("intro", "").format(period=p.label_long)),
        f'<table cellspacing="0" cellpadding="0" style="border-collapse:collapse;margin:6px 0 14px"><tr>{cells}</tr></table>',
        paragraph(p.ai_summary or p.narrative),
    ]
    if f["outs"]:
        parts.append(f'<p style="margin:14px 0 4px;font-weight:bold;color:{MAROON}">Centres with outstanding returns</p>')
        parts.append(table_html(["S/N", "Service Centre", "Region", "Days Missed", "Missed Dates", "Tier", "Weeks in a row"],
                                [[i, o["name"], o["region"], _num(o["days"]), o["dates"] or "—", o["tier"], o["streak"]]
                                 for i, o in enumerate(f["outs"], 1)],
                                ["center", "left", "left", "center", "left", "center", "center"],
                                lambda i, j, v: tier_css.get(v, "") if j == 5 else ("color:#C0272D;font-weight:bold"
                                                                                    if j == 6 and isinstance(v, int) and v >= 2 else "")))
    if f["regions"]:
        parts.append(f'<p style="margin:14px 0 4px;font-weight:bold;color:{MAROON}">Compliance by region</p>')
        parts.append(table_html(["Rank", "Region", "Centres", "Defaulting", "Compliance"],
                                [[r["rank"], r["region"].title(), r["total"], r["outstanding"], f"{r['rate']}%"] for r in f["regions"]],
                                ["center", "left", "center", "center", "center"],
                                lambda i, j, v: ("color:#2E7D32;font-weight:bold" if j == 4 and float(str(v).rstrip('%')) >= 90
                                                 else "color:#C0272D;font-weight:bold" if j == 4 and float(str(v).rstrip('%')) < 75
                                                 else "")))
    parts.append(paragraph(cfg.get("followup", {}).get("sign_off", "Kind regards,\nQuality Assurance Unit"), "margin-top:16px"))
    html_body = wrap_html("".join(parts))
    text = [f"Call-Over Attestation Summary – {p.label_long}", "", p.narrative, ""]
    for o in f["outs"]:
        text.append(f"- {o['name']} ({o['region']}): {_num(o['days'])} day(s) missed, {o['tier']}")
    subject = es.get("subject", "Call-Over Attestation Summary – {period}").format(period=p.label_long)
    return {"to": es.get("to", ""), "cc": es.get("cc", ""), "subject": subject, "html": html_body, "text": "\n".join(text)}


def register_summary_email(rr):
    """Colour-coded summary email for any non-call-over report."""
    cfg = load_config()
    s = rr.summary
    lb = s.get("labels", {"open": "Open", "closed": "Closed", "rate": "closure rate"})
    unit = s.get("unit", "item")
    kpis = [(f"Total {unit}s", _num(s.get("total")), MAROON)]
    if s.get("status_known"):
        kpis += [(lb["open"], _num(s.get("open")), RED), (lb["closed"], _num(s.get("closed")), "#2E7D32"),
                 (lb["rate"].capitalize(), f"{s.get('closure_rate')}%", MAROON)]
    if s.get("extra_total"):
        kpis.append((s.get("count_label", "").capitalize(), _num(s["extra_total"]), MAROON))
    cells = "".join(
        f'<td style="padding:10px 14px;border:1px solid #E3E3E3;background:#FAFAFA;font-family:{FONT}">'
        f'<div style="font-size:11px;color:#6B6B6B">{esc(k)}</div>'
        f'<div style="font-size:22px;font-weight:bold;color:{c}">{esc(v)}</div></td>' for k, v, c in kpis)
    parts = [
        f'<div style="background:{RED};color:#fff;padding:14px 18px;font-size:16px;font-weight:bold;font-family:{FONT}">'
        f"{esc(rr.type_name)} · {esc(rr.label_long)}</div>", '<div style="height:12px"></div>',
        paragraph("Dear All,"),
        paragraph(f"Please find below the summary of the {rr.type_name} for {rr.label_long}. The full report is attached."),
        f'<table cellspacing="0" cellpadding="0" style="border-collapse:collapse;margin:6px 0 14px"><tr>{cells}</tr></table>',
        paragraph(rr.ai_summary or rr.narrative)]
    if s.get("by_category"):
        parts.append(f'<p style="margin:14px 0 4px;font-weight:bold;color:{MAROON}">By type</p>')
        heads = ["Type", "Count"] + ([lb["open"]] if s.get("status_known") and not s.get("count_rows") else [])
        rows = [[c["name"], _num(c["count"])] + ([_num(c["open"])] if s.get("status_known") and not s.get("count_rows") else [])
                for c in s["by_category"][:10]]
        parts.append(table_html(heads, rows, ["left"] + ["center"] * (len(heads) - 1)))
    if s.get("by_region") and len(s["by_region"]) > 1:
        parts.append(f'<p style="margin:14px 0 4px;font-weight:bold;color:{MAROON}">By region</p>')
        parts.append(table_html(["Region", "Count", lb["open"]] if s.get("status_known") else ["Region", "Count"],
                                [[r["name"].title(), _num(r["count"])] + ([_num(r["open"])] if s.get("status_known") else [])
                                 for r in s["by_region"]], ["left", "center", "center"]))
    parts.append(paragraph(cfg.get("followup", {}).get("sign_off", "Kind regards,\nQuality Assurance Unit"), "margin-top:16px"))
    return {"to": cfg.get("email_summary", {}).get("to", ""), "cc": cfg.get("email_summary", {}).get("cc", ""),
            "subject": f"{rr.type_name} – {rr.label_long}", "html": wrap_html("".join(parts)),
            "text": f"{rr.type_name} – {rr.label_long}\n\n{rr.narrative}"}
