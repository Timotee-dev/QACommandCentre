"""Creates SAMPLE weekly call-over workbooks (made-up data) for testing the history features.
Usage: python sample/make_weeks.py [number_of_weeks] [output_folder]"""
import datetime as dt
import os
import random
import sys

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

REGIONS = {
    "LAGOS ISLAND": ["MARINA", "BROAD STREET", "VICTORIA ISLAND", "AJOSE ADEOGUN", "LEKKI PHASE 1", "AJAH"],
    "LAGOS MAINLAND": ["OGUDU", "IKEJA GRA", "ALLEN AVENUE", "YABA", "SURULERE", "LASU", "IKOTUN"],
    "LAGOS WEST": ["IKORODU", "ALAGBADO", "EGBEDA", "OJO", "FESTAC"],
    "SOUTH WEST": ["IBADAN DUGBE", "IBADAN BODIJA", "ABEOKUTA", "AKURE", "OSOGBO", "ONDO", "ILE-IFE"],
    "ABUJA": ["WUYE", "CONOIL - UTAKO", "GARKI", "WUSE II", "MAITAMA", "KUBWA", "GWARINPA"],
    "NORTH CENTRAL": ["JOS", "LOKOJA", "MINNA", "ILORIN", "MAKURDI", "LAFIA"],
    "NORTH WEST": ["KOFAR RUWA - KANO", "BOMPAI - KANO", "KACHIA ROAD", "KADUNA AHMADU BELLO WAY", "SOKOTO", "KATSINA"],
    "NORTH EAST": ["MAIDUGURI", "BAUCHI", "YOLA", "GOMBE"],
    "SOUTH EAST": ["OKPARA AVENUE - ENUGU", "ONITSHA", "ABA", "OWERRI", "AWKA", "NNEWI"],
    "SOUTH SOUTH": ["PORT HARCOURT TRANS AMADI", "BENIN AKPAKPAVA", "WARRI", "UYO", "CALABAR", "ASABA", "YENAGOA"],
    "MID WEST": ["AUCHI", "SAPELE", "AGBOR", "UGHELLI", "EKPOMA", "OKADA", "IRRUA", "ABRAKA"],
}
EXCEPTIONS = ["Call-over not done within T+1", "Unauthorised GL posting", "Missing KYC documents",
              "BVN mismatch on account opening", "Cash shortage not reported", "Vault register not updated",
              "ATM replenishment variance", "Suspense account not cleared", "Signature mismatch",
              "1XPRESS transaction not reconciled"]
CHRONIC = {"OWERRI": .85, "AGBOR": .7, "SAPELE": .6, "BAUCHI": .55, "IKOTUN": .5, "KACHIA ROAD": .45}


def centres():
    out = []
    for i, (region, names) in enumerate(REGIONS.items()):
        for j, name in enumerate(names):
            out.append((name, region, f"{1000 + i * 40 + j * 3:04d}"))
    return out


def make_week(path, monday, rnd, improve=0.0):
    days = [monday + dt.timedelta(d) for d in range(5)]
    wb = Workbook()
    fill, white = PatternFill("solid", fgColor="C0272D"), Font(bold=True, color="FFFFFF")

    def head(ws, title, cols):
        ws.append([title]); ws["A1"].font = Font(bold=True, size=13); ws.append([]); ws.append(cols)
        for c in ws[3]:
            c.fill, c.font = fill, white

    out_ws = wb.active; out_ws.title = "OUTSTANDING"
    head(out_ws, f"SAMPLE DATA — OUTSTANDING CALL-OVER RETURNS {days[0]:%d}-{days[-1]:%d %b %Y}",
         ["S/N", "SOL ID", "SERVICE CENTRE", "REGION", "CALL-OVER DATE", "STATUS"])
    comp_ws = wb.create_sheet("COMPLETED")
    head(comp_ws, "SAMPLE DATA — 100% COMPLIANT", ["S/N", "SOL ID", "SERVICE CENTRE", "REGION"])
    sn = cn = 1
    for name, region, sol in centres():
        p = CHRONIC.get(name, 0.12) * (1 - improve)
        if rnd.random() < p:
            n = rnd.choice([1, 1, 2, 2, 3, 4, 5]) if name not in CHRONIC else rnd.choice([2, 3, 4, 5])
            for d in sorted(rnd.sample(days, n)):
                out_ws.append([sn, sol, name, region, d, "OUTSTANDING"]); out_ws.cell(out_ws.max_row, 5).number_format = "dd/mm/yyyy"; sn += 1
        else:
            comp_ws.append([cn, sol, name, region]); cn += 1
    exc_ws = wb.create_sheet("EXCEPTION")
    head(exc_ws, "SAMPLE DATA — EXCEPTIONS", ["S/N", "DATE", "SOL ID", "SERVICE CENTRE", "REGION", "EXCEPTION", "NO OF EXCEPTIONS", "STATUS"])
    en = 1
    for name, region, sol in rnd.sample(centres(), 28):
        exc_ws.append([en, rnd.choice(days), sol, name, region, rnd.choice(EXCEPTIONS), rnd.randint(1, 5),
                       rnd.choice(["RESOLVED", "RESOLVED", "PENDING", "OPEN"])])
        exc_ws.cell(exc_ws.max_row, 2).number_format = "dd/mm/yyyy"; en += 1
    wb.save(path)


def main(weeks=8, folder=None):
    folder = folder or os.path.join(os.path.dirname(os.path.abspath(__file__)), "weeks")
    os.makedirs(folder, exist_ok=True)
    first = dt.date(2026, 6, 1)
    rnd = random.Random(42)
    paths = []
    for w in range(weeks):
        monday = first + dt.timedelta(weeks=w)
        path = os.path.join(folder, f"SAMPLE Call-Over {monday:%Y-%m-%d} ({monday:%d %b} - {monday + dt.timedelta(4):%d %b}).xlsx")
        make_week(path, monday, rnd, improve=0.04 * w)
        paths.append(path)
    print(f"Created {weeks} sample weeks in {folder}")
    return paths


if __name__ == "__main__":
    main(int(sys.argv[1]) if len(sys.argv) > 1 else 8, sys.argv[2] if len(sys.argv) > 2 else None)
