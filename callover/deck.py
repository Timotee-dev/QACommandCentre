"""Builds the branded call-over attestation deck with python-pptx.

Everything (fonts, colours, tables, charts) is native PowerPoint, so the deck can
still be edited by hand afterwards.
"""
import datetime as dt
import os
import random
import tempfile

from lxml import etree
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

from .analysis import fmt_dates, fmt_int, fmt_pct, plural

ALIGN = {"l": PP_ALIGN.LEFT, "c": PP_ALIGN.CENTER, "r": PP_ALIGN.RIGHT}
ANCHOR = {"t": MSO_ANCHOR.TOP, "m": MSO_ANCHOR.MIDDLE, "b": MSO_ANCHOR.BOTTOM}

W, H = 13.333, 7.5
MX = 0.55            # side margin
TOP = 1.62           # content top (below banner + subtitle)
BOTTOM = 6.88        # content bottom (above footer)
CW = W - 2 * MX      # content width


def _hex(value):
    return RGBColor.from_string(value.replace("#", "").upper())


class Deck:
    def __init__(self, cfg, template_path=None):
        self.cfg = cfg
        self.c = {k: _hex(v) for k, v in cfg["colors"].items()}
        self.c["white"] = _hex("FFFFFF")
        self.font = cfg.get("font", "Century Gothic")
        self.banner = cfg.get("header_style", "banner") != "plain"
        self.footer_text = ""
        self.page = 0
        self.template = template_path if template_path and os.path.exists(template_path) else None
        if self.template:
            self.prs = Presentation(self.template)
            self._clear_slides()
            self.layout = self._blank_layout()
            self.bg_path = None
        else:
            self.prs = Presentation()
            self.prs.slide_width, self.prs.slide_height = Inches(W), Inches(H)
            self.layout = self.prs.slide_layouts[6]
            self.bg_path = self._make_background()
        # Scale everything if the template is not 16:9 13.333in wide.
        self.sx = self.prs.slide_width / Inches(W)
        self.sy = self.prs.slide_height / Inches(H)

    # ------------------------------------------------------------------ setup
    def _clear_slides(self):
        ids = self.prs.slides._sldIdLst
        for sld in list(ids):
            self.prs.part.drop_rel(sld.rId)
            ids.remove(sld)

    def _blank_layout(self):
        layouts = list(self.prs.slide_layouts)
        for lay in layouts:
            if "blank" in (lay.name or "").lower():
                return lay
        return min(layouts, key=lambda lay: len(lay.placeholders))

    def _make_background(self):
        """White background with a subtle, sparse dot cluster in the bottom-left corner."""
        from PIL import Image, ImageDraw
        scale = 2
        w, h = 1600 * scale, 900 * scale
        img = Image.new("RGB", (w, h), "white")
        d = ImageDraw.Draw(img)
        rnd = random.Random(11)
        base = tuple(int(self.cfg["colors"]["primary"][i:i + 2], 16) for i in (0, 2, 4))
        step = 26 * scale
        for gx in range(0, 360 * scale, step):
            for gy in range(h - 300 * scale, h, step):
                dist = ((gx / (360 * scale)) ** 2 + ((h - gy) / (300 * scale)) ** 2) ** 0.5
                if dist > 1 or rnd.random() > (1 - dist) * 0.75:
                    continue
                strength = 0.10 + 0.22 * (1 - dist)
                col = tuple(int(255 - (255 - c) * strength) for c in base)
                r = (2.5 + 3.5 * (1 - dist) * rnd.random() + 1.5) * scale
                d.ellipse([gx - r, gy - r, gx + r, gy + r], fill=col)
        path = os.path.join(tempfile.gettempdir(), "callover_bg.png")
        img.save(path)
        return path

    # ---------------------------------------------------------------- helpers
    def X(self, v):
        return Emu(int(Inches(v) * self.sx))

    def Y(self, v):
        return Emu(int(Inches(v) * self.sy))

    def color(self, name):
        if isinstance(name, RGBColor):
            return name
        return self.c.get(name) or _hex(name)

    def style_run(self, run, size=14, bold=False, italic=False, color="ink"):
        f = run.font
        f.name = self.font
        f.size = Pt(size)
        f.bold = bold
        f.italic = italic
        f.color.rgb = self.color(color)

    def text(self, slide, x, y, w, h, content, size=14, bold=False, italic=False, color="ink",
             align="l", anchor="t", spacing=1.0, space_after=0, wrap=True):
        """content: a string ('\\n' = new paragraph) or a list of paragraphs;
        a paragraph is a string or a list of (text, {overrides}) runs."""
        box = slide.shapes.add_textbox(self.X(x), self.Y(y), self.X(w), self.Y(h))
        tf = box.text_frame
        tf.word_wrap = wrap
        tf.vertical_anchor = ANCHOR[anchor]
        for side in ("margin_left", "margin_right", "margin_top", "margin_bottom"):
            setattr(tf, side, Inches(0.02))
        paras = content.split("\n") if isinstance(content, str) else content
        for i, para in enumerate(paras):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.alignment = ALIGN[align]
            p.line_spacing = spacing
            if space_after:
                p.space_after = Pt(space_after)
            runs = [(para, {})] if isinstance(para, str) else para
            for txt, over in runs:
                r = p.add_run()
                r.text = txt
                self.style_run(r, over.get("size", size), over.get("bold", bold),
                               over.get("italic", italic), over.get("color", color))
        return box

    def rect(self, slide, x, y, w, h, fill, shape=MSO_SHAPE.RECTANGLE, line=None):
        s = slide.shapes.add_shape(shape, self.X(x), self.Y(y), self.X(w), self.Y(h))
        s.fill.solid()
        s.fill.fore_color.rgb = self.color(fill)
        if line:
            s.line.color.rgb = self.color(line)
            s.line.width = Pt(0.75)
        else:
            s.line.fill.background()
        s.shadow.inherit = False
        if shape == MSO_SHAPE.ROUNDED_RECTANGLE:
            s.adjustments[0] = 0.08
        return s

    # ------------------------------------------------------------------ slides
    def new_slide(self, title=None, subtitle=None, numbered=True):
        slide = self.prs.slides.add_slide(self.layout)
        for ph in list(slide.placeholders):
            ph._element.getparent().remove(ph._element)
        if self.bg_path:
            slide.shapes.add_picture(self.bg_path, 0, 0, self.prs.slide_width, self.prs.slide_height)
        if title:
            if self.banner:
                self.rect(slide, 0, 0, W, 1.0, "primary")
                # brand circle mark, partly off the top-right corner
                self.rect(slide, W - 1.05, -0.55, 1.5, 1.5, "dark", shape=MSO_SHAPE.OVAL)
                self.text(slide, MX, 0.0, W - 2.3, 1.0, title, size=26, bold=True, color="white", anchor="m")
                if subtitle:
                    self.text(slide, MX, 1.07, CW, 0.45, subtitle, size=13, italic=True, color="muted", anchor="m")
            else:
                self.text(slide, MX, 0.3, CW, 0.7, title, size=26, bold=True, color="primary", anchor="m")
                self.rect(slide, MX, 1.0, 1.6, 0.06, "primary")
                if subtitle:
                    self.text(slide, MX, 1.07, CW, 0.45, subtitle, size=13, italic=True, color="muted", anchor="m")
        if numbered:
            self.page += 1
            self.text(slide, MX, 7.05, CW - 0.6, 0.3, self.footer_text, size=9, color="muted", align="r", anchor="m")
            self.text(slide, W - MX - 0.5, 7.05, 0.5, 0.3, str(self.page + 1), size=9, bold=True,
                      color="primary", align="r", anchor="m")
        return slide

    def stat_card(self, slide, x, y, w, h, value, label, note="", accent="primary"):
        self.rect(slide, x, y, w, h, "card", shape=MSO_SHAPE.ROUNDED_RECTANGLE)
        self.rect(slide, x, y + 0.18, 0.07, h - 0.36, accent)
        self.text(slide, x + 0.25, y + 0.12, w - 0.4, h * 0.5, value, size=32, bold=True, color=accent, anchor="m")
        self.text(slide, x + 0.25, y + h * 0.55, w - 0.4, 0.35, label, size=13, bold=True, color="ink")
        if note:
            self.text(slide, x + 0.25, y + h * 0.55 + 0.32, w - 0.4, 0.3, note, size=11, color="muted")

    def insight(self, slide, x, y, w, h, body, title="Reading the chart"):
        self.rect(slide, x, y, w, h, "card", shape=MSO_SHAPE.ROUNDED_RECTANGLE)
        self.rect(slide, x, y + 0.2, 0.07, h - 0.4, "primary")
        self.text(slide, x + 0.3, y + 0.22, w - 0.5, 0.45, title, size=15, bold=True, color="primary")
        paras = body if isinstance(body, list) else [body]
        self.text(slide, x + 0.3, y + 0.75, w - 0.5, h - 0.95, paras, size=13, color="ink",
                  spacing=1.1, space_after=8)

    # ----------------------------------------------------------------- tables
    def _borders(self, cell, color_hex, vertical=False):
        tcPr = cell._tc.get_or_add_tcPr()
        for tag in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
            old = tcPr.find(qn(tag))
            if old is not None:
                tcPr.remove(old)
        for i, tag in enumerate(("a:lnL", "a:lnR", "a:lnT", "a:lnB")):
            ln = etree.Element(qn(tag), w="6350", cap="flat", cmpd="sng", algn="ctr")
            if tag in ("a:lnL", "a:lnR") and not vertical:
                etree.SubElement(ln, qn("a:noFill"))
            else:
                fill = etree.SubElement(ln, qn("a:solidFill"))
                etree.SubElement(fill, qn("a:srgbClr"), val=color_hex)
            tcPr.insert(i, ln)

    def table(self, slide, x, y, w, max_h, headers, rows, widths, aligns=None, styler=None,
              max_row_h=0.55, header=True, vertical_lines=False, font_size=None):
        n_rows = len(rows) + (1 if header else 0)
        n_cols = len(widths)
        row_h = min(max_row_h, max_h / max(n_rows, 1))
        head_h = min(row_h, 0.5) if header else 0
        if header and rows:
            row_h = min(max_row_h, (max_h - head_h) / len(rows))
        size = font_size or (14 if row_h >= 0.45 else 13 if row_h >= 0.38 else 12 if row_h >= 0.32 else 11)
        shape = slide.shapes.add_table(n_rows, n_cols, self.X(x), self.Y(y), self.X(w),
                                       self.Y(head_h + row_h * (n_rows - (1 if header else 0))))
        tbl = shape.table
        tbl.horz_banding = False
        tbl.first_row = header
        total = float(sum(widths))
        for i, frac in enumerate(widths):
            tbl.columns[i].width = self.X(w * frac / total)
        for r in range(n_rows):
            tbl.rows[r].height = self.Y(head_h if (header and r == 0) else row_h)
        aligns = aligns or ["l"] * n_cols
        line_hex = self.cfg["colors"]["line"]
        all_rows = ([headers] if header else []) + rows
        for r, values in enumerate(all_rows):
            is_head = header and r == 0
            body_index = r - (1 if header else 0)
            for c in range(n_cols):
                cell = tbl.cell(r, c)
                value = values[c] if c < len(values) else ""
                self._borders(cell, self.cfg["colors"]["primary"] if is_head else line_hex, vertical_lines)
                cell.fill.solid()
                if is_head:
                    cell.fill.fore_color.rgb = self.c["primary"]
                else:
                    cell.fill.fore_color.rgb = self.c["white"] if body_index % 2 == 0 else _hex("F7F7F7")
                cell.margin_left = cell.margin_right = Inches(0.1)
                cell.margin_top = cell.margin_bottom = Inches(0.02)
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                tf = cell.text_frame
                tf.word_wrap = True
                p = tf.paragraphs[0]
                p.alignment = ALIGN[aligns[c]]
                run = p.add_run()
                run.text = "" if value is None else str(value)
                over = {}
                if styler and not is_head:
                    over = styler(body_index, c, value) or {}
                self.style_run(run, over.get("size", size), over.get("bold", is_head),
                               False, "white" if is_head else over.get("color", "ink"))
        return shape

    # ----------------------------------------------------------------- charts
    def _chart_fonts(self, chart, size=12):
        chart.font.name = self.font
        chart.font.size = Pt(size)
        chart.font.color.rgb = self.c["ink"]

    def bar_chart(self, slide, x, y, w, h, categories, series, horizontal=False, stacked=False,
                  point_colors=None, legend=False, number_format="#,##0;;;", gap=55, label_color=None,
                  label_size=12, axis_size=12):
        data = CategoryChartData(number_format=number_format)
        data.categories = categories
        for name, values, _ in series:
            data.add_series(name, values)
        if horizontal:
            kind = XL_CHART_TYPE.BAR_STACKED if stacked else XL_CHART_TYPE.BAR_CLUSTERED
        else:
            kind = XL_CHART_TYPE.COLUMN_STACKED if stacked else XL_CHART_TYPE.COLUMN_CLUSTERED
        chart = slide.shapes.add_chart(kind, self.X(x), self.Y(y), self.X(w), self.Y(h), data).chart
        chart.has_title = False
        self._chart_fonts(chart, axis_size)
        chart.has_legend = legend
        if legend:
            chart.legend.position = XL_LEGEND_POSITION.BOTTOM
            chart.legend.include_in_layout = False
            chart.legend.font.name = self.font
            chart.legend.font.size = Pt(12)
        plot = chart.plots[0]
        plot.gap_width = gap
        if stacked:
            plot.overlap = 100
        plot.has_data_labels = True
        dl = plot.data_labels
        dl.font.name = self.font
        dl.font.size = Pt(label_size)
        dl.font.bold = True
        dl.font.color.rgb = self.color(label_color or ("white" if stacked else "ink"))
        dl.number_format = number_format
        dl.number_format_is_linked = False
        dl.position = XL_LABEL_POSITION.CENTER if stacked else XL_LABEL_POSITION.OUTSIDE_END
        for s, (_, _, col) in zip(plot.series, series):
            s.format.fill.solid()
            s.format.fill.fore_color.rgb = self.color(col)
            s.invert_if_negative = False
        if point_colors:
            for i, col in enumerate(point_colors):
                pt = plot.series[0].points[i]
                pt.format.fill.solid()
                pt.format.fill.fore_color.rgb = self.color(col)
        va = chart.value_axis
        va.has_major_gridlines = False
        va.visible = False
        va.minimum_scale = 0
        ca = chart.category_axis
        ca.tick_labels.font.name = self.font
        ca.tick_labels.font.size = Pt(axis_size)
        ca.tick_labels.font.color.rgb = self.c["ink"]
        ca.format.line.color.rgb = self.c["line"]
        ca.has_major_gridlines = False
        if horizontal:
            ca.reverse_order = True  # first category at the top
        return chart

    def doughnut(self, slide, x, y, w, h, categories, values, colors, centre_value, centre_label):
        data = CategoryChartData(number_format="0")
        data.categories = categories
        data.add_series("Centres", values)
        chart = slide.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, self.X(x), self.Y(y), self.X(w), self.Y(h), data).chart
        chart.has_title = False
        self._chart_fonts(chart, 12)
        chart.has_legend = True
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False
        chart.legend.font.name = self.font
        chart.legend.font.size = Pt(12)
        plot = chart.plots[0]
        plot.has_data_labels = False
        hole = plot._element.find(qn("c:holeSize"))
        if hole is None:
            hole = etree.SubElement(plot._element, qn("c:holeSize"))
        hole.set("val", "62")
        for i, col in enumerate(colors):
            pt = plot.series[0].points[i]
            pt.format.fill.solid()
            pt.format.fill.fore_color.rgb = self.color(col)
            pt.format.line.color.rgb = self.c["white"]
        # Big number in the middle of the ring (legend takes ~0.5in at the bottom).
        ring_h = h - 0.55
        self.text(slide, x, y + ring_h / 2 - 0.42, w, 0.6, centre_value, size=30, bold=True,
                  color="primary", align="c", anchor="m")
        self.text(slide, x, y + ring_h / 2 + 0.16, w, 0.35, centre_label, size=12, color="muted",
                  align="c", anchor="m")
        return chart

    def save(self, path):
        self.prs.save(path)


# ====================================================================== deck
def _tier_ranges(rules):
    out = {}
    ordered = sorted(rules, key=lambda t: -t["min_days"])
    upper = None
    for t in ordered:
        lo = t["min_days"]
        if upper is None:
            out[t["name"]] = f"{lo}+ days"
        elif upper - 1 == lo:
            out[t["name"]] = f"{lo} day" + ("" if lo == 1 else "s")
        else:
            out[t["name"]] = f"{lo}–{upper - 1} days"
        upper = lo
    return out


def _tier_color(name, rules):
    order = [t["name"] for t in sorted(rules, key=lambda t: -t["min_days"])]
    palette = ["dark", "primary", "ash", "muted"]
    return palette[min(order.index(name), 3)] if name in order else "ash"


def _chunks(items, size, slack=3):
    """Split into slides without leaving a near-empty last slide: up to size+slack rows stay on one
    slide; otherwise rows are spread evenly across the slides."""
    n = len(items)
    if n <= size + slack:
        return [items]
    pages = -(-n // size)
    per = -(-n // pages)
    return [items[i:i + per] for i in range(0, n, per)]


def build_deck(report, cfg, out_path, template_path=None):
    d = Deck(cfg, template_path)
    title = cfg.get("report_title", "Call-Over Attestation Report")
    period = report["period_text"]
    d.footer_text = f"{cfg.get('division', '')}  |  {title}  |  {report['period_short']}"
    rules = report["tier_rules"]
    ranges = _tier_ranges(rules)
    outs = report["outstanding"]
    comp = report["completed"]
    total = report["total"]

    # ---------------------------------------------------------------- 1 title
    s = d.new_slide(numbered=False)
    d.rect(s, 0, 0, 6.4, H, "primary")
    d.rect(s, 5.55, -0.9, 2.2, 2.2, "dark", shape=MSO_SHAPE.OVAL)
    d.text(s, 0.7, 1.25, 5.3, 0.4, cfg.get("organisation", "").upper(), size=13, bold=True, color="white")
    d.rect(s, 0.7, 1.75, 0.9, 0.06, "white")
    d.text(s, 0.7, 2.0, 5.4, 2.0, title, size=36, bold=True, color="white", anchor="t", spacing=0.95)
    d.text(s, 0.7, 4.15, 5.4, 0.6, period, size=20, color="white")
    d.text(s, 0.7, 4.75, 5.4, 0.5, cfg.get("division", ""), size=14, italic=True, color="white")
    d.text(s, 7.1, 5.6, 5.6, 0.4, [[("Prepared by: ", {"bold": True}), (cfg.get("prepared_by", ""), {})]],
           size=13, color="ink")
    d.text(s, 7.1, 6.0, 5.6, 0.4, f"Date: {dt.date.today():%d %B %Y}", size=13, color="muted")

    # ------------------------------------------------------- 2 executive summary
    s = d.new_slide("Executive Summary", f"Call-over attestation status for {period}")
    cards = [
        (fmt_int(total), "Centres Reviewed", "in this period", "ink"),
        (fmt_int(len(comp)), "100% Compliant", f"{report['compliance_rate']} of centres", "good"),
        (fmt_int(len(outs)), "Outstanding", f"{report['outstanding_rate']} of centres", "primary"),
        (fmt_int(report["total_days"]), "Missed Days", "across defaulting centres", "dark"),
    ]
    exc = report["exceptions"] if cfg.get("include_exception_slides", True) else None
    if exc:
        note = f"{fmt_int(exc['pending'])} pending" if exc["has_status"] else f"across {plural(exc['centres'], 'centre')}"
        cards.append((fmt_int(exc["total"]), "Exceptions", note, "primary"))
    gap = 0.22
    cw = (CW - gap * (len(cards) - 1)) / len(cards)
    for i, (v, label, note, col) in enumerate(cards):
        d.stat_card(s, MX + i * (cw + gap), TOP, cw, 1.6, v, label, note, accent=col)
    box_y = TOP + 1.6 + 0.3
    d.rect(s, MX, box_y, CW, BOTTOM - box_y, "card", shape=MSO_SHAPE.ROUNDED_RECTANGLE)
    d.rect(s, MX, box_y + 0.25, 0.07, BOTTOM - box_y - 0.5, "primary")
    d.text(s, MX + 0.35, box_y + 0.25, CW - 0.7, 0.45, "Summary", size=16, bold=True, color="primary")
    d.text(s, MX + 0.35, box_y + 0.75, CW - 0.7, BOTTOM - box_y - 0.95, report["narrative"], size=18,
           spacing=1.25)

    # --------------------------------------------------- 3 compliance overview
    s = d.new_slide("Compliance Overview", "Share of centres fully compliant, and how far behind the defaulters are")
    d.doughnut(s, MX, TOP + 0.05, 4.2, BOTTOM - TOP - 0.05,
               [f"100% Compliant ({len(comp)})", f"Outstanding ({len(outs)})"],
               [len(comp), len(outs)], ["good", "primary"], report["compliance_rate"], "compliant")
    tiers = [(n, v) for n, v in report["tiers"].items()]
    if outs:
        d.text(s, MX + 4.45, TOP, 4.2, 0.4, "Defaulting centres by days missed", size=13, bold=True)
        d.bar_chart(s, MX + 4.35, TOP + 0.4, 4.4, BOTTOM - TOP - 0.4,
                    [f"{n}\n({ranges.get(n, '')})" for n, _ in tiers], [("Centres", [v for _, v in tiers], "primary")],
                    point_colors=[_tier_color(n, rules) for n, _ in tiers], number_format="#,##0", axis_size=12,
                    label_size=16)
        body = [
            f"The ring shows {fmt_int(len(comp))} of {fmt_int(total)} centres ({report['compliance_rate']}) "
            f"completed every call-over return for the period.",
            "The bars group the " + plural(len(outs), "defaulting centre") + " by working days missed: "
            + "; ".join(f"{n} = {ranges.get(n, '')}" for n, _ in tiers) + ".",
        ]
        worst = tiers[0]
        if worst[1]:
            body.append(f"{plural(worst[1], 'centre')} in the {worst[0]} tier need immediate follow-up.")
    else:
        body = [f"All {fmt_int(total)} centres completed every call-over return for the period. "
                "There are no defaulting centres to report."]
    d.insight(s, MX + 8.95, TOP, CW - 8.95, BOTTOM - TOP, body)

    # ------------------------------------------------------ 4 top defaulters
    if outs:
        top_n = min(int(cfg.get("top_defaulters_count", 15)), len(outs))
        top = outs[:top_n]
        s = d.new_slide("Top Defaulters", f"Centres with the most missed call-over days — top {top_n}")
        d.bar_chart(s, MX, TOP, 8.4, BOTTOM - TOP, [c["name"] for c in top],
                    [("Days missed", [c["days"] for c in top], "primary")], horizontal=True,
                    point_colors=[_tier_color(c["tier"], rules) for c in top], number_format="#,##0",
                    gap=40 if top_n > 8 else 70, axis_size=11 if top_n > 10 else 12)
        lead = top[0]
        body = ["Each bar is a service centre; its length is the number of working days with no call-over.",
                f"{lead['name']} leads with {plural(lead['days'], 'day')} missed."]
        legend = [[(f"■ {t['name']}", {"bold": True, "color": _tier_color(t["name"], rules)}),
                   (f"  {ranges[t['name']]}", {})] for t in rules]
        d.insight(s, MX + 8.7, TOP, CW - 8.7, BOTTOM - TOP, body + ["Colour key:"] + legend)

    # ------------------------------------------------------ 5 regional view
    regions = report["regions"]
    if report["has_region"] and len(regions) > 1 and outs:
        regs = regions[:14]
        axis = 11 if len(regs) > 10 else 12
        if report["region_full"]:
            s = d.new_slide("Compliance by Region", "Number of compliant and defaulting centres in each region")
            d.bar_chart(s, MX, TOP, 8.4, BOTTOM - TOP, [r["name"].title() for r in regs],
                        [("Outstanding", [r["outstanding"] for r in regs], "primary"),
                         ("100% Compliant", [r["completed"] for r in regs], "ash")],
                        horizontal=True, stacked=True, legend=True, gap=45, axis_size=axis)
            worst = regs[0]
            best = max(regions, key=lambda r: (r["rate"], r["total"]))
            clean_regs = [r for r in regions if r["outstanding"] == 0]
            body = ["Each bar is a region: red is defaulting centres, grey is fully compliant centres.",
                    f"{worst['name'].title()} has the most defaulting centres ({worst['outstanding']} of {worst['total']}, "
                    f"{fmt_pct(worst['completed'], worst['total'])} compliant)."]
            if clean_regs:
                body.append(f"{plural(len(clean_regs), 'region')} had no defaulters: "
                            + ", ".join(r["name"].title() for r in clean_regs[:6]) + ("…" if len(clean_regs) > 6 else "") + ".")
            else:
                body.append(f"{best['name'].title()} has the best compliance at {fmt_pct(best['completed'], best['total'])}.")
        else:
            regs = [r for r in regs if r["outstanding"]]
            s = d.new_slide("Defaulters by Region", "Number of centres with outstanding returns in each region")
            d.bar_chart(s, MX, TOP, 8.4, BOTTOM - TOP, [r["name"].title() for r in regs],
                        [("Outstanding", [r["outstanding"] for r in regs], "primary")],
                        horizontal=True, number_format="#,##0", gap=45, axis_size=axis)
            worst = regs[0]
            body = ["Each bar is a region; its length is the number of centres with outstanding call-over returns.",
                    f"{worst['name'].title()} has the most defaulting centres ({worst['outstanding']}), "
                    f"with {plural(worst['days'], 'missed day')} between them."]
        d.insight(s, MX + 8.7, TOP, CW - 8.7, BOTTOM - TOP, body)

    # ------------------------------------------------------ 6 missed dates
    if outs and report["has_dates"] and len(report["date_counts"]) > 1:
        dates = report["date_counts"]
        s = d.new_slide("Most-Missed Dates", "How many centres failed to call over on each working day")
        many = len(dates) > 12
        labels = [f"{x:%d %b}" if many else f"{x:%a}\n{x:%d %b}" for x, _ in dates]
        d.bar_chart(s, MX, TOP, 8.4, BOTTOM - TOP, labels, [("Centres", [n for _, n in dates], "primary")],
                    number_format="#,##0", gap=50 if not many else 30, axis_size=10 if many else 12,
                    label_size=11 if many else 14)
        peak = max(dates, key=lambda t: t[1])
        low = min(dates, key=lambda t: t[1])
        body = ["Each column is a working day; its height is the number of centres with no call-over that day.",
                f"{peak[0]:%A %d %B} was the most missed day ({plural(peak[1], 'centre')}).",
                f"{low[0]:%A %d %B} had the fewest misses ({plural(low[1], 'centre')})."]
        d.insight(s, MX + 8.7, TOP, CW - 8.7, BOTTOM - TOP, body)

    # ------------------------------------------------- outstanding tables
    if outs:
        per = int(cfg.get("rows_per_table_slide", 12))
        pages = _chunks(outs, per)
        headers, widths, aligns = ["S/N", "Service Centre"], [0.65, 3.2], ["c", "l"]
        if report["has_region"]:
            headers.append("Region"); widths.append(1.9); aligns.append("l")
        if report["has_area"]:
            headers.append("Area"); widths.append(2.2); aligns.append("l")
        headers.append("Days Missed"); widths.append(1.3); aligns.append("c")
        if report["has_dates"]:
            headers.append("Missed Dates"); widths.append(2.4); aligns.append("l")
        headers.append("Tier"); widths.append(1.15); aligns.append("c")
        tier_col = len(headers) - 1
        days_col = headers.index("Days Missed")
        n = 0
        for i, page in enumerate(pages, 1):
            suffix = f" ({i} of {len(pages)})" if len(pages) > 1 else ""
            s = d.new_slide("Outstanding Call-Over Returns" + suffix,
                            f"{plural(len(outs), 'centre')} with outstanding returns, highest first")
            rows = []
            tiers_on_page = []
            for c in page:
                n += 1
                row = [n, c["name"]]
                if report["has_region"]:
                    row.append(c["region"].title())
                if report["has_area"]:
                    row.append(c["area"])
                row.append(fmt_int(c["days"]))
                if report["has_dates"]:
                    row.append(fmt_dates(c["dates"]))
                row.append(c["tier"])
                rows.append(row)
                tiers_on_page.append(c["tier"])

            def styler(r, col, value, tiers_on_page=tiers_on_page):
                if col == tier_col:
                    return {"bold": True, "color": _tier_color(tiers_on_page[r], rules)}
                if col == days_col:
                    return {"bold": True}
                return {}
            d.table(s, MX, TOP, CW, BOTTOM - TOP, headers, rows, widths, aligns, styler)

    # ------------------------------------------------- 100% compliance grid
    if comp:
        cols = int(cfg.get("compliance_grid_columns", 4))
        rows_per = int(cfg.get("compliance_grid_rows", 12))
        per = cols * rows_per
        pages = _chunks(comp, per, slack=cols * 3)
        any_late = any(c["late"] for c in comp)
        for i, page in enumerate(pages, 1):
            suffix = f" ({i} of {len(pages)})" if len(pages) > 1 else ""
            s = d.new_slide("Centres with 100% Compliance" + suffix,
                            f"{plural(len(comp), 'centre')} completed every call-over return for the period")
            nrows = -(-len(page) // cols)
            grid = [["" for _ in range(cols)] for _ in range(nrows)]
            for j, c in enumerate(page):  # fill down each column, then across
                grid[j % nrows][j // nrows] = ("✓  " + c["name"] + (" *" if c["late"] else ""))
            foot = 0.45 if any_late else 0
            longest = max(len(c["name"]) for c in page)
            grid_font = 11 if longest > 26 or nrows > 13 else 12 if longest > 20 or nrows > 11 else 13
            d.table(s, MX, TOP, CW, BOTTOM - TOP - foot, None, grid, [1] * cols, ["l"] * cols,
                    styler=lambda r, c, v: {"color": "good" if v else "ink", "bold": False},
                    header=False, vertical_lines=True, max_row_h=0.5, font_size=grid_font)
            if any_late:
                d.text(s, MX, BOTTOM - 0.32, CW, 0.32,
                       "* Submitted late — moved from Outstanding to 100% Compliance.", size=11, italic=True,
                       color="muted")

    # ------------------------------------------------- exceptions
    if exc:
        s = d.new_slide("Exception Overview", "Exceptions logged during call-over for the period")
        cards = [(fmt_int(exc["total"]), "Total Exceptions", f"{fmt_int(exc['records'])} records", "primary"),
                 (fmt_int(exc["centres"]), "Centres Affected", "with at least one exception", "ink")]
        if exc["has_status"]:
            cards += [(fmt_int(exc["pending"]), "Pending", fmt_pct(exc["pending"], exc["total"]) + " of total", "dark"),
                      (fmt_int(exc["resolved"]), "Resolved", fmt_pct(exc["resolved"], exc["total"]) + " of total", "good")]
        cw = (CW - gap * (len(cards) - 1)) / len(cards)
        for i, (v, label, note, col) in enumerate(cards):
            d.stat_card(s, MX + i * (cw + gap), TOP, cw, 1.45, v, label, note, accent=col)
        cy = TOP + 1.7
        if exc["has_theme"] and exc["themes"]:
            items = exc["themes"][:8]
            what = "exception type"
        else:
            items = exc["top_centres"][:8]
            what = "service centre"
        d.bar_chart(s, MX, cy, 8.4, BOTTOM - cy, [t for t, _ in items], [("Exceptions", [v for _, v in items], "primary")],
                    horizontal=True, number_format="#,##0", gap=40, axis_size=11)
        lead = items[0]
        body = [f"Each bar is an {what}; its length is the number of exceptions logged." if what[0] in "aeiou"
                else f"Each bar is a {what}; its length is the number of exceptions logged.",
                f"'{lead[0]}' is the largest at {fmt_int(lead[1])} ({fmt_pct(lead[1], exc['total'])} of all exceptions)."]
        d.insight(s, MX + 8.7, cy, CW - 8.7, BOTTOM - cy, body)

        pend = exc["pending_table"]
        if pend:
            show_owner = cfg.get("show_ticket_owner_names", False) and exc["has_owner"]
            headers, widths, aligns = ["S/N", "Service Centre"], [0.65, 2.8], ["c", "l"]
            if report["has_region"]:
                headers.append("Region"); widths.append(1.8); aligns.append("l")
            if exc["has_theme"]:
                headers.append("Exception"); widths.append(4.0); aligns.append("l")
            headers.append("Count"); widths.append(0.9); aligns.append("c")
            if exc["has_status"]:
                headers.append("Status"); widths.append(1.2); aligns.append("c")
            if show_owner:
                headers.append("Ticket Owner"); widths.append(1.8); aligns.append("l")
            pages = _chunks(pend, int(cfg.get("rows_per_table_slide", 12)))
            n = 0
            for i, page in enumerate(pages, 1):
                suffix = f" ({i} of {len(pages)})" if len(pages) > 1 else ""
                label = "Pending Exceptions" if exc["has_status"] else "Exceptions Logged"
                s = d.new_slide(label + suffix, f"{plural(len(pend), 'open item')} awaiting resolution, largest first"
                                if exc["has_status"] else "All exceptions logged, largest first")
                rows = []
                for m in page:
                    n += 1
                    row = [n, m["centre"]]
                    if report["has_region"]:
                        row.append(m["region"].title())
                    if exc["has_theme"]:
                        row.append(m["exc_type"])
                    row.append(fmt_int(m["n"]))
                    if exc["has_status"]:
                        row.append(m["status"].title())
                    if show_owner:
                        row.append(m["owner"])
                    rows.append(row)
                count_col = headers.index("Count")
                d.table(s, MX, TOP, CW, BOTTOM - TOP, headers, rows, widths, aligns,
                        styler=lambda r, c, v: {"bold": True} if c == count_col else {})

    # ------------------------------------------------- appendix
    s = d.new_slide("Appendix: Method & Data Notes", "How the figures in this report were produced")
    src = os.path.basename(report["source"]) or "—"
    sheets = ", ".join(f"{role.title()} → '{name}'" for role, name in report["sheets_used"].items())
    out_cols = report["columns_used"].get("outstanding", {})
    if "days" in out_cols:
        how = f"Days missed are taken from the '{out_cols['days']}' column."
    elif "date" in out_cols:
        how = f"Days missed = number of distinct dates in the '{out_cols['date']}' column for each centre."
    else:
        how = "Days missed = number of missed days marked for each centre (one row or mark per missed day)."
    notes = [
        [("Source file: ", {"bold": True}), (src, {})],
        [("Sheets used: ", {"bold": True}), (sheets, {})],
        [("Counting: ", {"bold": True}), (how + " A centre is 100% compliant when it has no outstanding call-over "
                                          "return for the period.", {})],
        [("Severity tiers: ", {"bold": True}), ("; ".join(f"{t['name']} = {ranges[t['name']]} missed" for t in rules) + ".", {})],
    ]
    if report["moved_late"]:
        notes.append([("Late submissions moved to 100% Compliance: ", {"bold": True}),
                      (", ".join(report["moved_late"]) + ".", {})])
    if exc:
        notes.append([("Exceptions: ", {"bold": True}),
                      ("Counted from the exception count column where present, otherwise one per row. "
                       + ("'Pending' covers statuses such as Pending, Open or Outstanding." if exc["has_status"] else ""), {})])
    notes.append([("Generated: ", {"bold": True}), (f"{dt.datetime.now():%d %B %Y, %H:%M} with Call-Over Report Maker.", {})])
    d.rect(s, MX, TOP, CW, BOTTOM - TOP, "card", shape=MSO_SHAPE.ROUNDED_RECTANGLE)
    d.rect(s, MX, TOP + 0.25, 0.07, BOTTOM - TOP - 0.5, "primary")
    d.text(s, MX + 0.4, TOP + 0.3, CW - 0.8, BOTTOM - TOP - 0.5, notes, size=15, spacing=1.15, space_after=12)

    # ------------------------------------------------- closing
    s = d.new_slide(numbered=False)
    d.rect(s, 0, 0, W, H, "primary")
    d.rect(s, W - 3.2, H - 2.6, 4.4, 4.4, "dark", shape=MSO_SHAPE.OVAL)
    d.rect(s, -1.0, -1.2, 2.6, 2.6, "dark", shape=MSO_SHAPE.OVAL)
    d.text(s, 0, 2.55, W, 1.2, "Thank You", size=54, bold=True, color="white", align="c", anchor="m")
    d.text(s, 0, 3.75, W, 0.5, f"{cfg.get('division', '')}", size=16, italic=True, color="white", align="c")

    d.save(out_path)
    return out_path
