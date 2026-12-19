"""Audit evidence pack: everything QA produced for a date range, in one zip with an index."""
import calendar
import datetime as dt
import io
import re
import zipfile

from django.conf import settings
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

from . import documents, scorecard
from .emailing import make_eml
from .models import FollowUp, Period, RegisterReport


def _safe(text):
    return re.sub(r"\s+", " ", re.sub(r"[^\w .\-]+", "", text)).strip() or "file"


def build_pack(start, end):
    periods = list(Period.objects.filter(report_type="callover", start__lte=end, end__gte=start).order_by("start"))
    regs = list(RegisterReport.objects.filter(start__lte=end, end__gte=start).order_by("report_type", "start"))
    fus = list(FollowUp.objects.filter(period__in=periods).select_related("period"))
    index = []
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        def add_file(arc, path, what, period, extra=""):
            if path and path.exists():
                z.write(path, arc)
                index.append([what, period, arc, extra])

        for p in periods:
            base = f"01 Call-over attestation/{_safe(p.label)}"
            add_file(f"{base}/{p.deck_file}", settings.REPORT_DIR / p.deck_file if p.deck_file else None,
                     "Call-over deck", p.label_long, f"{p.rate}% compliant")
            data, name = documents.build_memo(p)
            z.writestr(f"{base}/{name}", data)
            index.append(["Call-over memo", p.label_long, f"{base}/{name}", "AI commentary used" if p.ai_summary else ""])
            em = documents.summary_email(p)
            z.writestr(f"{base}/Email summary - {_safe(p.label)}.eml", make_eml(em["to"], em["cc"], em["subject"], em["html"], em["text"]))
            index.append(["Call-over email summary", p.label_long, f"{base}/Email summary - {_safe(p.label)}.eml", ""])
            add_file(f"{base}/Source - {p.source_name}", settings.UPLOAD_DIR / p.source_file if p.source_file else None,
                     "Source workbook", p.label_long, p.source_name)
        for rr in regs:
            base = f"02 Other reports/{_safe(rr.type_name)}/{_safe(rr.label)}"
            add_file(f"{base}/{rr.deck_file}", settings.REPORT_DIR / rr.deck_file if rr.deck_file else None,
                     f"{rr.type_name} deck", rr.label_long, "")
            em = documents.register_summary_email(rr)
            z.writestr(f"{base}/Email summary.eml", make_eml(em["to"], em["cc"], em["subject"], em["html"], em["text"]))
            index.append([f"{rr.type_name} email summary", rr.label_long, f"{base}/Email summary.eml", ""])
            add_file(f"{base}/Source - {rr.source_name}", settings.UPLOAD_DIR / rr.source_file if rr.source_file else None,
                     "Source workbook", rr.label_long, rr.source_name)
        for f in fus:
            arc = f"03 Follow-ups/{_safe(f.period.label)}/{_safe(f.level_name)} - {_safe(f.recipient)}.eml"
            z.writestr(arc, make_eml(f.to, f.cc, f.subject, f.body_html, f.body_text))
            index.append(["Follow-up email", f.period.label_long, arc, f.get_status_display()])
        if fus:
            wb = Workbook()
            ws = wb.active
            ws.title = "Follow-up log"
            ws.append(["Week", "Level", "Recipient", "To", "CC", "Centres", "Status", "Sent", "Responded", "Note"])
            for c in ws[1]:
                c.font, c.fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="C0272D")
            for f in fus:
                ws.append([f.period.label_long, f.level_name, f.recipient, f.to, f.cc,
                           ", ".join(c["name"] for c in f.centres), f.get_status_display(),
                           f.sent_at.strftime("%d/%m/%Y %H:%M") if f.sent_at else "",
                           f.responded_at.strftime("%d/%m/%Y %H:%M") if f.responded_at else "", f.note])
            for col, w in zip("ABCDEFGHIJ", [22, 14, 22, 30, 30, 40, 22, 16, 16, 40]):
                ws.column_dimensions[col].width = w
            b = io.BytesIO()
            wb.save(b)
            z.writestr("03 Follow-ups/Follow-up log.xlsx", b.getvalue())
            index.append(["Follow-up log", f"{start:%d %b %Y} – {end:%d %b %Y}", "03 Follow-ups/Follow-up log.xlsx", f"{len(fus)} emails"])
        m = start.replace(day=1)
        while m <= end:
            res = scorecard.compute(m)
            if res["rows"]:
                arc = f"04 Scorecards/Service Centre Scorecard - {m:%Y-%m %B}.xlsx"
                z.writestr(arc, scorecard.workbook(res))
                index.append(["Centre scorecard", res["label"], arc, f"{len(res['rows'])} centres, average {res['average']}"])
            m = (m.replace(day=calendar.monthrange(m.year, m.month)[1]) + dt.timedelta(days=1))

        try:
            from fieldops.models import CollectionException, DayCheck
            fx = CollectionException.objects.filter(date__gte=start, date__lte=end).select_related("officer__profile", "branch", "resolved_by")
            dc = DayCheck.objects.filter(date__gte=start, date__lte=end).select_related("officer__profile", "branch")
        except Exception:
            fx, dc = [], []
        if fx or dc:
            wb = Workbook()
            ws = wb.active
            ws.title = "Exceptions"
            ws.append(["Date", "Type", "Branch", "Officer", "Staff code", "Amount", "Details", "Status", "Resolution", "Resolved by"])
            for e in fx:
                ws.append([e.date, e.get_kind_display(), e.branch.name, e.officer.get_full_name() or e.officer.username,
                           getattr(e.officer.profile, "staff_code", ""), float(e.amount), e.details, e.get_status_display(),
                           e.resolution, e.resolved_by.username if e.resolved_by else ""])
            ws2 = wb.create_sheet("End-of-day checks")
            ws2.append(["Date", "Branch", "Officer", "Staff code", "Receipts", "Collected", "Paid in", "Paid in on time", "Result"])
            for c in dc:
                ws2.append([c.date, c.branch.name, c.officer.get_full_name() or c.officer.username, getattr(c.officer.profile, "staff_code", ""),
                            c.receipts, float(c.collected), float(c.deposited), float(c.deposited_on_time), c.get_status_display()])
            for sh in (ws, ws2):
                for cell in sh[1]:
                    cell.font, cell.fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="C0272D")
            b = io.BytesIO()
            wb.save(b)
            z.writestr("05 Field collections/Field collections control.xlsx", b.getvalue())
            index.append(["Field collections: exceptions and end-of-day checks", f"{start:%d %b %Y} – {end:%d %b %Y}",
                          "05 Field collections/Field collections control.xlsx", f"{len(fx)} exceptions, {len(dc)} checks"])

        wb = Workbook()
        ws = wb.active
        ws.title = "Index"
        ws.append([f"QA evidence pack: {start:%d %B %Y} – {end:%d %B %Y}"])
        ws["A1"].font = Font(bold=True, size=14, color="C0272D")
        ws.append([f"Generated {dt.datetime.now():%d %B %Y %H:%M} by QA Command Centre. {len(index)} items."])
        ws.append([])
        ws.append(["Item", "Period", "File in this pack", "Notes"])
        for c in ws[4]:
            c.font, c.fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="C0272D")
        for row in index:
            ws.append(row)
        for col, w in zip("ABCD", [30, 26, 90, 30]):
            ws.column_dimensions[col].width = w
        b = io.BytesIO()
        wb.save(b)
        z.writestr("00 INDEX.xlsx", b.getvalue())
        z.writestr("00 README.txt", (
            f"QA evidence pack for {start:%d %B %Y} to {end:%d %B %Y}\r\n\r\n"
            "01 Call-over attestation: weekly decks, memos, email summaries and the source workbooks\r\n"
            "02 Other reports: decks, email summaries and source workbooks (exceptions, GL, CCTV, BVN, charges)\r\n"
            "03 Follow-ups: every follow-up email to Area Managers, plus a log of status, dates and notes\r\n"
            "04 Scorecards: service centre QA scorecards per month\r\n\r\n"
            "00 INDEX.xlsx lists every file in this pack.\r\n"))
    name = f"QA Evidence Pack {start:%d %b %Y} - {end:%d %b %Y}.zip"
    return buf.getvalue(), name, {"callover": len(periods), "registers": len(regs), "followups": len(fus), "items": len(index)}
