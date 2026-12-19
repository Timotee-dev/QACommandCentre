"""Branded deck for register-style reports (exceptions, GL, CCTV, BVN, charges…)."""
import datetime as dt
import os

from pptx.enum.shapes import MSO_SHAPE

from .analysis import fmt_int, fmt_pct, plural
from .deck import BOTTOM, CW, MX, TOP, W, H, Deck, _chunks

SEV_COLORS = ["dark", "primary", "ash", "muted"]


def _n(v):
    return fmt_int(v) if float(v).is_integer() else f"{v:,.1f}"


def _money(v):
    return f"{v:,.2f}" if abs(v) < 1000 else f"{v:,.0f}"


def _short_money(v):
    a = abs(v)
    for div, suf in ((1e9, "bn"), (1e6, "M"), (1e3, "K")):
        if a >= div:
            return f"{v / div:,.1f}{suf}"
    return f"{v:,.0f}"


def _bars(d, s, x, y, w, h, rows, value="count", color="primary", colors=None, limit=10, fmt="#,##0"):
    rows = rows[:limit]
    d.bar_chart(s, x, y, w, h, [str(r["name"])[:48] for r in rows], [("Items", [r[value] for r in rows], color)],
                horizontal=True, number_format=fmt, gap=40 if len(rows) > 6 else 70,
                axis_size=11 if len(rows) > 8 else 12, point_colors=colors)


def build_register_deck(rtype, s, items, cfg, out_path, template_path=None, source_name=""):
    d = Deck(cfg, template_path)
    title = rtype.get("title", rtype["name"])
    unit = s["unit"]
    units = unit + "s"
    period = s["period_text"]
    d.footer_text = f"{cfg.get('division', '')}  |  {title}  |  {s['period_short']}"
    has = s["has"]
    lb = s["labels"]

    # ---- title
    sl = d.new_slide(numbered=False)
    d.rect(sl, 0, 0, 6.4, H, "primary")
    d.rect(sl, 5.55, -0.9, 2.2, 2.2, "dark", shape=MSO_SHAPE.OVAL)
    d.text(sl, 0.7, 1.25, 5.3, 0.4, cfg.get("organisation", "").upper(), size=13, bold=True, color="white")
    d.rect(sl, 0.7, 1.75, 0.9, 0.06, "white")
    d.text(sl, 0.7, 2.0, 5.4, 2.2, title, size=32 if len(title) < 40 else 26, bold=True, color="white", spacing=0.95)
    d.text(sl, 0.7, 4.3, 5.4, 0.6, period, size=20, color="white")
    d.text(sl, 0.7, 4.9, 5.4, 0.5, cfg.get("division", ""), size=14, italic=True, color="white")
    d.text(sl, 7.1, 5.6, 5.6, 0.4, [[("Prepared by: ", {"bold": True}), (cfg.get("prepared_by", ""), {})]], size=13)
    d.text(sl, 7.1, 6.0, 5.6, 0.4, f"Date: {dt.date.today():%d %B %Y}", size=13, color="muted")

    # ---- executive summary
    sl = d.new_slide("Executive Summary", f"{rtype['name']} · {period}")
    cards = [(_n(s["total"]), f"Total {units.title()}", f"{fmt_int(s['records'])} records", "ink")]
    if s["status_known"]:
        cards += [(_n(s["open"]), lb["open"], fmt_pct(s["open"], s["total"]) + " of total", "primary"),
                  (_n(s["closed"]), lb["closed"], f"{lb['rate']} {s['closure_rate']}%" if s["closure_rate"] is not None else "", "good")]
    if s.get("extra_total"):
        cards.append((_n(s["extra_total"]), s["count_label"].title() or "Count", "in total", "dark"))
    elif s["centres"] and not s["count_rows"]:
        cards.append((fmt_int(s["centres"]), "Centres Affected", "with at least one", "dark"))
    if s["by_currency"]:
        c = s["by_currency"][0]
        cards.append((_short_money(c["total"]), f"Total Value ({c['currency']})",
                      f"{_short_money(c['open'])} {lb['open'].lower()}" if s["status_known"] else "", "dark"))
    elif s["over_90"]:
        cards.append((_n(s["over_90"]), "Over 90 Days Old", "ageing items", "dark"))
    cards = cards[:5]
    gap = 0.22
    cw = (CW - gap * (len(cards) - 1)) / len(cards)
    for i, (v, label, note, col) in enumerate(cards):
        d.stat_card(sl, MX + i * (cw + gap), TOP, cw, 1.6, v, label, note, accent=col)
    by = TOP + 1.9
    d.rect(sl, MX, by, CW, BOTTOM - by, "card", shape=MSO_SHAPE.ROUNDED_RECTANGLE)
    d.rect(sl, MX, by + 0.25, 0.07, BOTTOM - by - 0.5, "primary")
    d.text(sl, MX + 0.35, by + 0.25, CW - 0.7, 0.45, "Summary", size=16, bold=True, color="primary")
    d.text(sl, MX + 0.35, by + 0.75, CW - 0.7, BOTTOM - by - 0.95, s["narrative"], size=17, spacing=1.2)

    # ---- status + severity
    if s["status_known"] or s["by_severity"]:
        sl = d.new_slide("Status Overview", f"{lb['open']} vs {lb['closed'].lower()}" + (", and how serious" if s["by_severity"] else ""))
        x = MX
        body = []
        solo = not s["by_severity"]
        if s["status_known"]:
            d.doughnut(sl, x, TOP + 0.05, 6.2 if solo else 4.2, BOTTOM - TOP - 0.05,
                       [f"{lb['closed']} ({_n(s['closed'])})", f"{lb['open']} ({_n(s['open'])})"],
                       [s["closed"], s["open"]], ["good", "primary"],
                       f"{s['closure_rate']}%" if s["closure_rate"] is not None else "—", lb["rate"])
            body.append(f"The ring shows {_n(s['closed'])} of {_n(s['open'] + s['closed'])} {units} "
                        f"{lb['closed'].lower()} ({lb['rate']} {s['closure_rate']}%); {_n(s['open'])} {lb['open'].lower()}.")
            x += 4.35
        if s["by_severity"]:
            sev = s["by_severity"][:6]
            d.text(sl, x + 0.1, TOP, 4.3, 0.4, f"{units.title()} by risk rating", size=13, bold=True)
            d.bar_chart(sl, x, TOP + 0.4, 4.4, BOTTOM - TOP - 0.4, [r["name"] for r in sev],
                        [("Items", [r["count"] for r in sev], "primary")],
                        point_colors=[SEV_COLORS[min(i, 3)] for i in range(len(sev))], number_format="#,##0", label_size=14)
            body.append("The bars show how many " + units + " carry each risk rating: "
                        + "; ".join(f"{r['name']} = {_n(r['count'])}" for r in sev) + ".")
        ix = MX + (6.7 if solo else 8.95)
        d.insight(sl, ix, TOP, CW - (ix - MX), BOTTOM - TOP, body)

    # ---- categories
    if s["by_category"]:
        rows = s["by_category"]
        cat_title = "Findings by Type" if s["count_rows"] else f"{units.title()} by Type"
        sl = d.new_slide(cat_title, ("Among " + lb["open"].lower() + " " + units if rtype.get("categories_open_only") and s["status_known"]
                                     else "The most common types") + ", largest first")
        _bars(d, sl, MX, TOP, 8.4, BOTTOM - TOP, rows)
        top = rows[0]
        base = s["open"] if (rtype.get("categories_open_only") and s["status_known"]) else s["total"]
        body = ["Each bar is a type; its length is how many were recorded.",
                f"'{top['name']}' is the largest at {_n(top['count'])} ({fmt_pct(top['count'], base)})."]
        if s["status_known"] and top["open"] and not rtype.get("categories_open_only"):
            body.append(f"{_n(top['open'])} of these are {lb['open'].lower()}.")
        if len(rows) >= 3:
            share = sum(r["count"] for r in rows[:3])
            body.append(f"The top three types make up {fmt_pct(share, base)}.")
        d.insight(sl, MX + 8.7, TOP, CW - 8.7, BOTTOM - TOP, body)

    # ---- regions
    if len(s["by_region"]) > 1:
        rows = s["by_region"][:14]
        sl = d.new_slide(f"{units.title()} by Region", "Where the issues are concentrated")
        if s["status_known"]:
            d.bar_chart(sl, MX, TOP, 8.4, BOTTOM - TOP, [r["name"].title() for r in rows],
                        [(lb["open"], [r["open"] for r in rows], "primary"),
                         (lb["closed"], [r["count"] - r["open"] for r in rows], "ash")],
                        horizontal=True, stacked=True, legend=True, gap=45, axis_size=11 if len(rows) > 10 else 12)
        else:
            _bars(d, sl, MX, TOP, 8.4, BOTTOM - TOP, [dict(r, name=r["name"].title()) for r in rows], limit=14)
        top = rows[0]
        d.insight(sl, MX + 8.7, TOP, CW - 8.7, BOTTOM - TOP,
                  ["Each bar is a region" + (f"; red is {lb['open'].lower()}, grey is {lb['closed'].lower()}." if s["status_known"] else "; its length is the number of " + units + "."),
                   f"{top['name'].title()} has the most ({_n(top['count'])}, {fmt_pct(top['count'], s['total'])} of the total)."])

    # ---- centres
    if s["top_centres"] and s["centres"] > 1 and not s["count_rows"]:
        rows = s["top_centres"][:12]
        sl = d.new_slide("Service Centres with the Most " + units.title(), f"Top {len(rows)} centres")
        _bars(d, sl, MX, TOP, 8.4, BOTTOM - TOP, rows, limit=12)
        top = rows[0]
        body = [f"Each bar is a service centre; its length is the number of {units} recorded.",
                f"{top['name']} leads with {_n(top['count'])}."]
        if s["status_known"]:
            body.append(f"{_n(top['open'])} of them are {lb['open'].lower()}.")
        d.insight(sl, MX + 8.7, TOP, CW - 8.7, BOTTOM - TOP, body)
    elif s["by_ref"]:
        rows = s["by_ref"][:12]
        sl = d.new_slide(f"{units.title()} by Item", "Largest first")
        _bars(d, sl, MX, TOP, 8.4, BOTTOM - TOP, rows, limit=12)
        d.insight(sl, MX + 8.7, TOP, CW - 8.7, BOTTOM - TOP, [f"Each bar is one item; its length is the number of {units}."])

    # ---- value & ageing
    if s["by_currency"] or s["ageing"]:
        sl = d.new_slide("Value & Ageing", "How much is involved, and how long items have been outstanding")
        y = TOP
        if s["by_currency"]:
            rows = [[c["currency"], _money(c["total"]), _money(c["open"]) if s["status_known"] else "—", fmt_int(c["items"])]
                    for c in s["by_currency"][:6]]
            th = min(0.45 * (len(rows) + 1), 2.6)
            d.table(sl, MX, y, CW if not s["ageing"] else 5.6, th, ["Currency", "Total Value", "Still Open", "Items"],
                    rows, [1.2, 2, 2, 1], ["c", "r", "r", "c"], max_row_h=0.45)
        if s["ageing"]:
            ax = MX + (6.0 if s["by_currency"] else 0)
            aw = CW - (6.0 if s["by_currency"] else 0)
            d.text(sl, ax, y, aw, 0.4, f"{units.title()} by age", size=13, bold=True)
            d.bar_chart(sl, ax, y + 0.4, aw, BOTTOM - y - 0.4 - 1.25, [b["label"] for b in s["ageing"]],
                        [("Items", [b["count"] for b in s["ageing"]], "primary")],
                        point_colors=["ash", "ash", "primary", "primary", "dark"], number_format="#,##0;;;", label_size=13)
            d.insight(sl, ax, BOTTOM - 1.15, aw, 1.15,
                      f"{_n(s['over_90'])} {units if s['over_90'] != 1 else unit} {'are' if s['over_90'] != 1 else 'is'} older than 90 days "
                      f"({fmt_pct(s['over_90'], s['total'])}). Older items carry more risk and should be prioritised.",
                      title="Reading the chart")

    # ---- open items table
    open_items = [i for i in items if i.get("is_open")] if s["status_known"] else list(items)
    if open_items:
        open_items.sort(key=lambda i: (-(i.get("age") or 0), -(abs(i.get("amount") or 0)), -(i.get("count") or 1)))
        cap = 60
        shown = open_items[:cap]
        headers, widths, aligns, getters = ["S/N"], [0.6], ["c"], [None]
        for f, label, w, a in (("centre", "Service Centre", 2.6, "l"), ("ref", "Reference", 1.8, "l"),
                               ("region", "Region", 1.6, "l"), ("category", "Type", 3.6, "l"),
                               ("severity", "Risk", 1.0, "c"), ("status", "Status", 1.2, "c"),
                               ("amount", "Amount", 1.5, "r"), ("count", "Count", 0.8, "c"), ("age", "Age (days)", 1.1, "c")):
            if has.get(f) or (f == "count" and any(i.get("count", 1) != 1 for i in shown)) or (f == "age" and any(i.get("age") is not None for i in shown)):
                headers.append(label); widths.append(w); aligns.append(a); getters.append(f)
        pages = _chunks(shown, int(cfg.get("rows_per_table_slide", 12)))
        n = 0
        label = (lb["open"] + " " + units.title()) if s["status_known"] else units.title() + " Recorded"
        if label.lower().startswith(("exceptions", "flagged centres")):
            label = lb["open"] if not s["count_rows"] else "Flagged Centres"
        for pi, page in enumerate(pages, 1):
            suffix = f" ({pi} of {len(pages)})" if len(pages) > 1 else ""
            sub = f"{plural(len(open_items), 'item')}, oldest and largest first"
            if len(open_items) > cap:
                sub += f" · first {cap} shown; full list in the source workbook"
            sl = d.new_slide(label + suffix, sub)
            rows = []
            for it in page:
                n += 1
                row = [n]
                for g in getters[1:]:
                    v = it.get(g)
                    if g == "amount":
                        v = _money(v) if v is not None else "—"
                    elif g in ("count", "age"):
                        v = "—" if v is None else _n(v)
                    elif g == "region":
                        v = (v or "").title()
                    row.append(v or "—")
                rows.append(row)
            d.table(sl, MX, TOP, CW, BOTTOM - TOP, headers, rows, widths, aligns)

    # ---- appendix + close
    sl = d.new_slide("Appendix: Method & Data Notes", "How the figures in this report were produced")
    notes = [
        [("Source file: ", {"bold": True}), (os.path.basename(source_name) or "—", {})],
        [("Report type: ", {"bold": True}), (rtype["name"], {})],
        [("Counting: ", {"bold": True}), ("Each row is one " + unit + (" (or the number in the count column)." if has.get("count") else "."), {})],
    ]
    if s["status_known"]:
        notes.append([(f"{lb['open']} vs {lb['closed'].lower()}: ", {"bold": True}),
                      (f"{lb['open']} = status such as " + ", ".join(rtype.get("open_words", [])[:4]) + f"; {lb['closed'].lower()} = "
                       + ", ".join(rtype.get("closed_words", [])[:4]) + ".", {})])
    if s["ageing"]:
        notes.append([("Ageing: ", {"bold": True}), ("From the age column, or the item date to the end of the period.", {})])
    notes.append([("Generated: ", {"bold": True}), (f"{dt.datetime.now():%d %B %Y, %H:%M} with QA Command Centre.", {})])
    d.rect(sl, MX, TOP, CW, BOTTOM - TOP, "card", shape=MSO_SHAPE.ROUNDED_RECTANGLE)
    d.rect(sl, MX, TOP + 0.25, 0.07, BOTTOM - TOP - 0.5, "primary")
    d.text(sl, MX + 0.4, TOP + 0.3, CW - 0.8, BOTTOM - TOP - 0.5, notes, size=15, spacing=1.15, space_after=12)

    sl = d.new_slide(numbered=False)
    d.rect(sl, 0, 0, W, H, "primary")
    d.rect(sl, W - 3.2, H - 2.6, 4.4, 4.4, "dark", shape=MSO_SHAPE.OVAL)
    d.rect(sl, -1.0, -1.2, 2.6, 2.6, "dark", shape=MSO_SHAPE.OVAL)
    d.text(sl, 0, 2.55, W, 1.2, "Thank You", size=54, bold=True, color="white", align="c", anchor="m")
    d.text(sl, 0, 3.75, W, 0.5, cfg.get("division", ""), size=16, italic=True, color="white", align="c")
    d.save(out_path)
    return out_path
