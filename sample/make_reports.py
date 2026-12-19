"""SAMPLE files (made-up data) for every report type, plus a sample Area Manager contact list.
Usage: python sample/make_reports.py [output_folder]"""
import datetime as dt
import os
import random
import sys

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from make_weeks import REGIONS, centres  # noqa: E402

FILL, WHITE = PatternFill("solid", fgColor="C0272D"), Font(bold=True, color="FFFFFF")


def sheet(wb, name, title, headers, first=False):
    ws = wb.active if first else wb.create_sheet(name)
    ws.title = name
    ws.append([title]); ws["A1"].font = Font(bold=True, size=13); ws.append([]); ws.append(headers)
    for c in ws[3]:
        c.fill, c.font = FILL, WHITE
    for i in range(1, len(headers) + 1):
        ws.column_dimensions[chr(64 + i)].width = 24
    return ws


def exceptions(path, rnd):
    wb = Workbook()
    ws = sheet(wb, "DETAILED REPORT", "SAMPLE DATA — QA DETAILED REPORT JULY 2026",
               ["S/N", "SOL ID", "SERVICE CENTRE", "REGION", "EXCEPTION", "RISK LEVEL", "NO OF EXCEPTIONS", "STATUS", "DATE"], True)
    types = [("Call-over not done within T+1", "High"), ("Unauthorised GL posting", "High"), ("Missing KYC documents", "Medium"),
             ("BVN mismatch on account opening", "Medium"), ("Cash shortage not reported", "High"),
             ("Vault register not updated", "Medium"), ("Signature mismatch", "Low"), ("Dormant account reactivated without mandate", "High"),
             ("Customer file not properly arranged", "Low"), ("Cheque book register not updated", "Low")]
    sn = 1
    for name, region, sol in rnd.sample(centres(), 60):
        for _ in range(rnd.randint(1, 4)):
            t, risk = rnd.choice(types)
            ws.append([sn, sol, name, region, t, risk, rnd.randint(1, 5), rnd.choice(["CLOSED", "CLOSED", "CLOSED", "OPEN"]),
                       dt.date(2026, 7, rnd.randint(1, 31))])
            ws.cell(ws.max_row, 9).number_format = "dd/mm/yyyy"
            sn += 1
    summ = wb.create_sheet("SUMMARY")
    summ.append(["REGION", "TOTAL"])
    for r in REGIONS:
        summ.append([r, rnd.randint(10, 60)])
    wb.save(path)


def gl(path, rnd):
    wb = Workbook()
    s = sheet(wb, "SUMMARY", "SAMPLE DATA — GL OVERAGE SUMMARY", ["GL NAME", "TOTAL"], True)
    ws = sheet(wb, "CONSOLIDATED", "SAMPLE DATA — GL OVERAGE CONSOLIDATED (JAN–JUL 2026)",
               ["GL ACCOUNT", "GL NAME", "BRANCH", "REGION", "CURRENCY", "AMOUNT", "VALUE DATE", "STATUS"])
    gls = [("1100123", "Cash Suspense"), ("1100456", "ATM Settlement Suspense"), ("1200789", "NIBSS Inward Suspense"),
           ("1200111", "POS Settlement"), ("1300222", "Sundry Debtors"), ("1300333", "Unclaimed Balances"),
           ("1400444", "Funds Transfer Suspense"), ("1400555", "Clearing Suspense"), ("1500666", "FX Suspense"), ("1500777", "Interbranch")]
    for g in gls:
        s.append([g[1], rnd.randint(5, 40)])
    for _ in range(140):
        acct, name = rnd.choice(gls)
        c, r, _sol = rnd.choice(centres())
        ccy = rnd.choice(["NGN"] * 6 + ["USD", "GBP"])
        amt = round(rnd.uniform(5_000, 4_500_000) if ccy == "NGN" else rnd.uniform(50, 15_000), 2)
        ws.append([acct, name, c, r, ccy, amt, dt.date(2026, rnd.randint(1, 7), rnd.randint(1, 28)),
                   rnd.choice(["OUTSTANDING", "OUTSTANDING", "CLEARED"])])
        ws.cell(ws.max_row, 6).number_format = "#,##0.00"
        ws.cell(ws.max_row, 7).number_format = "dd/mm/yyyy"
    wb.save(path)


def cctv(path, rnd):
    wb = Workbook()
    ws = sheet(wb, "CCTV AUDIT", "SAMPLE DATA — CCTV CAMERA COVERAGE AUDIT",
               ["S/N", "SERVICE CENTRE", "REGION", "NO OF FAULTY CAMERAS", "DEFICIENCY", "STATUS"], True)
    defs = ["Banking hall camera not working", "Vault area not covered", "ATM gallery blind spot", "DVR not recording",
            "Teller point camera faulty", "Recording retention below 90 days"]
    for i, (name, region, _sol) in enumerate(centres(), 1):
        if rnd.random() < 0.3:
            ws.append([i, name, region, rnd.randint(1, 4), rnd.choice(defs), "FAULTY"])
        else:
            ws.append([i, name, region, 0, "No issue", "FUNCTIONAL"])
    wb.save(path)


def bvn(path, rnd):
    wb = Workbook()
    ws = sheet(wb, "BVN MACHINES & PRINTERS", "SAMPLE DATA — STATUS OF BVN ENROLMENT MACHINES & DATA CARD PRINTERS",
               ["S/N", "BRANCH NAME", "REGION", "DEVICE", "ISSUE CATEGORY", "STATUS", "DATE REPORTED"], True)
    issues = ["Complete disruption", "BVN machine faulty", "Data card printer faulty", "Closed for remodeling", "Fingerprint scanner faulty"]
    sn = 1
    for name, region, _sol in rnd.sample(centres(), 34):
        dev = rnd.choice(["BVN Enrolment Machine", "Data Card Printer"])
        ws.append([sn, name, region, dev, rnd.choice(issues), rnd.choice(["NOT WORKING", "NOT WORKING", "RESOLVED"]),
                   dt.date(2026, 7, rnd.randint(1, 31))])
        ws.cell(ws.max_row, 7).number_format = "dd/mm/yyyy"
        sn += 1
    wb.save(path)


def charges(path, rnd):
    wb = Workbook()
    ws = sheet(wb, "RTD REVIEW", "SAMPLE DATA — RTD OUTWARD CHEQUES CHARGES & VAT REVIEW",
               ["ACCOUNT NUMBER", "BRANCH", "REGION", "CHARGE", "VAT", "OBSERVATION", "TRANSACTION DATE"], True)
    obs = ["Appropriately charged", "Appropriately charged", "Appropriately charged", "Undercharged",
           "Not charged - not funded", "Not charged - funded"]
    for _ in range(160):
        name, region, _sol = rnd.choice(centres())
        o = rnd.choice(obs)
        ch = 0 if "Not charged" in o else (rnd.choice([250, 500, 1000]) if o == "Undercharged" else 1500)
        ws.append([f"00{rnd.randint(10_000_000, 99_999_999)}", name, region, ch, round(ch * 0.075, 2), o,
                   dt.date(2026, 7, rnd.randint(1, 31))])
        ws.cell(ws.max_row, 7).number_format = "dd/mm/yyyy"
    wb.save(path)


def contacts(path, rnd):
    wb = Workbook()
    ws = wb.active
    ws.title = "Contacts"
    ws.append(["Service Centre", "Area", "Region", "Area Manager", "Email", "CC (from 2nd notice)", "Escalate To (escalation)"])
    first = ["Adaeze", "Musa", "Funke", "Chinedu", "Halima", "Tunde", "Ngozi", "Ibrahim", "Kemi", "Emeka", "Bola"]
    for i, region in enumerate(REGIONS):
        fn = first[i % len(first)]
        ws.append(["", "", region.title(), f"{fn} (sample)", f"{fn.lower()}.am@example.com",
                   f"rm.{region.lower().replace(' ', '')}@example.com", "head.operations@example.com"])
    ws.append(["OWERRI", "", "", "Owerri BSM (sample)", "owerri.bsm@example.com", "rm.southeast@example.com", ""])
    wb.save(path)


def main(folder=None):
    folder = folder or os.path.join(os.path.dirname(os.path.abspath(__file__)), "reports")
    os.makedirs(folder, exist_ok=True)
    rnd = random.Random(5)
    files = {
        "SAMPLE QA Detailed Report July 2026.xlsx": exceptions,
        "SAMPLE GL Overage Jan-Jul 2026.xlsx": gl,
        "SAMPLE CCTV Audit July 2026.xlsx": cctv,
        "SAMPLE BVN Machines and Printers July 2026.xlsx": bvn,
        "SAMPLE RTD Charges and VAT Review July 2026.xlsx": charges,
        "SAMPLE Area Manager Contacts.xlsx": contacts,
    }
    for name, fn in files.items():
        fn(os.path.join(folder, name), rnd)
    print(f"Created {len(files)} sample files in {folder}")


if __name__ == "__main__":
    main(sys.argv[1] if len(sys.argv) > 1 else None)
