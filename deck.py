"""
deck.py - the Monday flash deck for the 10am management meeting (PowerPoint, built with python-pptx).

One message per slide: the week in five numbers, whether the data can be trusted, wastage, productivity,
stock, escalations, the trend, and this week's actions. Charts are native PowerPoint charts, so HQ can
restyle or re-read them; the numbers behind each one are in the consolidated workbook.
Outlets whose figures are provisional (items on hold) are marked * in every chart.
"""

from __future__ import annotations

import datetime as dt
import logging
from pathlib import Path

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from outputs import chain_kpis, outlet_kpis, primary_files

log = logging.getLogger("kopi")

ESPRESSO, CARAMEL, CARD = RGBColor(0x3B, 0x2A, 0x20), RGBColor(0xC8, 0x87, 0x3E), RGBColor(0xF6, 0xF1, 0xEC)
INK, MUTED, WHITE = RGBColor(0x26, 0x1C, 0x16), RGBColor(0x6B, 0x5E, 0x55), RGBColor(0xFF, 0xFF, 0xFF)
RED, AMBER, GREEN, GREY = (RGBColor(0xB3, 0x26, 0x1E), RGBColor(0xC7, 0x77, 0x00), RGBColor(0x2E, 0x7D, 0x32),
                           RGBColor(0x9E, 0x9E, 0x9E))
HEAD_FONT, BODY_FONT = "Cambria", "Calibri"
W, H = Inches(13.333), Inches(7.5)


def _text(slide, x, y, w, h, text, size=14, bold=False, colour=INK, font=BODY_FONT, align=PP_ALIGN.LEFT,
          anchor=MSO_ANCHOR.TOP, italic=False):
    """Add a text box in the deck's style (fonts, colour, alignment, wrapping). Every piece of text on every slide
    goes through here, so restyling the deck is a change in one place. A list of strings becomes separate
    paragraphs.
    """
    tb = slide.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = 0
    lines = text if isinstance(text, list) else [text]
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        r = p.add_run()
        r.text = line
        r.font.size, r.font.bold, r.font.italic, r.font.name = Pt(size), bold, italic, font
        r.font.color.rgb = colour
        if i:
            p.space_before = Pt(6)
    return tb


def _bullets(slide, x, y, w, h, items, size=16, colour=INK):
    """Add a bulleted list. The bullet is a real PowerPoint bullet set on the paragraph, not a typed '•', so it
    indents and wraps properly and HQ can edit the list in PowerPoint without the layout breaking.
    """
    tb = slide.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame
    tf.word_wrap = True
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(10)
        pPr = p._p.get_or_add_pPr()                   # a real bullet, not a typed "•"
        pPr.set("marL", "285750")
        pPr.set("indent", "-285750")
        bu = pPr.makeelement("{http://schemas.openxmlformats.org/drawingml/2006/main}buChar", {"char": "•"})
        pPr.append(bu)
        r = p.add_run()
        r.text = item
        r.font.size, r.font.name, r.font.color.rgb = Pt(size), BODY_FONT, colour
    return tb


class Deck:
    """Builds the Monday flash deck from one run. Every figure comes from the same run's outlet and chain KPIs
    (outputs.py), so the deck, the workbook and the notes always agree. Slides are added in meeting order and
    numbered as they go. A slide with nothing to say (no history yet, no stock-take sheets) is left out rather
    than shown empty.
    """
    def __init__(self, v, hist: list[dict] | None = None):
        """Work out the KPIs once for all slides, and start a 16:9 presentation on PowerPoint's blank layout so
        nothing from a default template leaks in.
        """
        self.v, self.cfg = v, v.cfg
        self.kpis = outlet_kpis(v)
        self.chain = chain_kpis(v, self.kpis)
        self.hist = hist or []
        self.prs = Presentation()
        self.prs.slide_width, self.prs.slide_height = W, H
        self.blank = self.prs.slide_layouts[6]
        self.n = 0

    # ---------- frame ----------
    def _slide(self, dark=False):
        """Add a blank slide: dark for the title and actions slides, light for content. This gives the meeting a
        clear start and end.
        """
        s = self.prs.slides.add_slide(self.blank)
        if dark:
            s.background.fill.solid()
            s.background.fill.fore_color.rgb = ESPRESSO
        self.n += 1
        return s

    def _content(self, title, kicker=None, notes=""):
        """Add a content slide with the standard frame: an action title, a one-line kicker (the so-what), a footer
        naming the week and the data sources, the slide number, and speaker notes explaining how the figures
        were derived. Every slide states its source, so no figure appears without provenance.
        """
        s = self._slide()
        _text(s, Inches(0.6), Inches(0.4), Inches(12.1), Inches(0.75), title, 30, True, ESPRESSO, HEAD_FONT)
        if kicker:
            _text(s, Inches(0.6), Inches(1.12), Inches(12.1), Inches(0.45), kicker, 15, False, MUTED)
        _text(s, Inches(0.6), Inches(7.0), Inches(9), Inches(0.3),
              f"{self.cfg['company']} weekly flash  ·  week ending {self.v.week_end:%d %b %Y}  ·  source: outlet reports and POS",
              10, colour=MUTED)
        _text(s, Inches(11.7), Inches(7.0), Inches(1.0), Inches(0.3), str(self.n), 10, colour=MUTED,
              align=PP_ALIGN.RIGHT)
        if notes:
            s.notes_slide.notes_text_frame.text = notes
        return s

    def _label(self, k):
        """Chart label for an outlet: its code, with ' *' if its figures are provisional (entries on hold). The
        asterisk is explained on the title slide, so a provisional figure is never presented as final.
        """
        return k["code"] + (" *" if k["status"] == "Provisional" else "")

    def _bar(self, s, x, y, w, h, cats, vals, colours, fmt='0.00"%"'):
        """A native PowerPoint bar chart (not a picture), biggest at the top, with value labels and no axis
        clutter. Native charts let HQ restyle a chart or read its data in PowerPoint, and the numbers stay
        checkable against the workbook. Colours are set per bar so outlets over a limit stand out in red.
        """
        cd = CategoryChartData()
        cd.categories = cats
        cd.add_series("Value", vals)
        chart = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, x, y, w, h, cd).chart
        chart.has_legend, chart.has_title = False, False
        chart.font.name, chart.font.size = BODY_FONT, Pt(12)
        chart.font.color.rgb = INK
        plot = chart.plots[0]
        plot.gap_width = 55
        plot.has_data_labels = True
        dl = plot.data_labels
        dl.number_format, dl.number_format_is_linked = fmt, False
        dl.position = XL_LABEL_POSITION.OUTSIDE_END
        dl.font.size, dl.font.color.rgb = Pt(12), INK
        chart.category_axis.reverse_order = True          # biggest at the top
        chart.category_axis.tick_labels.font.size = Pt(12)
        chart.category_axis.format.line.color.rgb = GREY
        va = chart.value_axis
        va.visible, va.has_major_gridlines = False, False
        for i, c in enumerate(colours):
            pt = plot.series[0].points[i]
            pt.format.fill.solid()
            pt.format.fill.fore_color.rgb = c
        return chart

    def _panel(self, s, x, y, w, h, big, label, lines):
        """A rounded card with one big number, its label and two or three supporting lines, placed beside a chart.
        Gives the meeting the chain-level figure at a glance while the chart shows the outlets behind it.
        """
        card = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h)
        card.adjustments[0] = 0.06
        card.fill.solid()
        card.fill.fore_color.rgb = CARD
        card.line.fill.background()
        card.shadow.inherit = False
        _text(s, x + Inches(0.3), y + Inches(0.25), w - Inches(0.6), Inches(0.9), big, 40, True, ESPRESSO, HEAD_FONT)
        _text(s, x + Inches(0.3), y + Inches(1.1), w - Inches(0.6), Inches(0.4), label, 13, colour=MUTED)
        _text(s, x + Inches(0.3), y + Inches(1.65), w - Inches(0.6), h - Inches(1.9), lines, 14)

    # ---------- slides ----------
    def title(self):
        """Title slide: the week, the company, how many outlets, when and by what it was prepared, and what the *
        on provisional figures means, stated before any chart uses it.
        """
        s = self._slide(dark=True)
        c = self.chain
        _text(s, Inches(0.9), Inches(2.3), Inches(11.5), Inches(1.0), "Weekly operations flash", 44, True, WHITE,
              HEAD_FONT)
        _text(s, Inches(0.9), Inches(3.35), Inches(11.5), Inches(0.6), f"Week ending {self.v.week_end:%A %d %B %Y}",
              22, False, CARAMEL)
        _text(s, Inches(0.9), Inches(4.2), Inches(11.5), Inches(0.9),
              [f"{self.cfg['company']}  ·  {c['outlets']} outlets  ·  prepared {dt.datetime.now():%d %b %Y %H:%M} by the report app",
               "Figures marked * are provisional: some of the outlet's entries are on hold until HQ checks them."],
              14, False, RGBColor(0xE8, 0xDD, 0xD3))
        s.notes_slide.notes_text_frame.text = (
            "Built automatically from this week's outlet reports and the POS export. Only files that passed "
            "validation are counted; blocked and missing outlets are listed on the data-quality slide.")

    def five_numbers(self):
        """The week in five numbers: outlets that reported, wastage, productivity, food cost (or net sales for a
        chain without a stock take) and escalations. The kicker line is generated from the config.yaml
        thresholds, so the headline always matches the limits HQ has set.
        """
        c, t = self.chain, self.cfg["thresholds"]
        s = self._content("The week in five numbers", self._so_what(),
                          "Read the headline, then the five numbers. The so-what line is generated from the thresholds "
                          "in config.yaml.")
        cards = [(f"{c['reported']}/{c['outlets']}", "outlets sent a report"),
                 (f"{c['wastage_pct']:.2f}%" if c["wastage_pct"] is not None else "-",
                  f"wastage, % of sales (limit {t['wastage_pct_of_sales_warn']}%)"),
                 (f"S${c['median_splh']:.0f}" if c["median_splh"] else "-", "median sales per labour hour"),
                 (f"{c['act_fc']:.1f}%" if c.get("act_fc") is not None else "-", "actual food cost, % of sales")
                 if self.v.tier2 else (f"S${c['sales'] / 1000:,.0f}k", "net sales counted (POS)"),
                 (str(c["escalations"]), "incidents escalated to area managers")
                 if self.v.tier3 else (str(c["open_holds"]), "entries on hold for HQ")]
        w, gap, x0, y = Inches(2.3), Inches(0.15), Inches(0.6), Inches(2.0)
        for i, (big, label) in enumerate(cards):
            x = x0 + i * (w + gap)
            card = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, Inches(2.6))
            card.adjustments[0] = 0.06
            card.fill.solid()
            card.fill.fore_color.rgb = CARD
            card.line.fill.background()
            card.shadow.inherit = False
            _text(s, x + Inches(0.25), y + Inches(0.45), w - Inches(0.5), Inches(1.0), big, 38, True, ESPRESSO,
                  HEAD_FONT)
            _text(s, x + Inches(0.25), y + Inches(1.55), w - Inches(0.5), Inches(0.9), label, 14, colour=MUTED)
        st = c["status"]
        _text(s, Inches(0.6), Inches(5.1), Inches(12.1), Inches(1.2),
              [f"Counted: {c['live']} outlets ({st['OK']} clean, {st['Provisional']} provisional). "
               f"Not counted: {st['Blocking']} blocked, {st['Missing']} missing.",
               f"{c['open_holds']} {'entry is' if c['open_holds'] == 1 else 'entries are'} on hold until HQ decides "
               "on them in the consolidated workbook."],
              15)

    def _so_what(self):
        """The one-line headline for the five-numbers slide: chain wastage against the limit, how many outlets are
        over it, and how many outlets aren't counted. Built from facts and thresholds only, never from
        judgement, so it can't overstate the week.
        """
        c, t = self.chain, self.cfg["thresholds"]
        over = [k for k in self.kpis if k["live"] and (k.get("wastage_pct") or 0) > t["wastage_pct_of_sales_warn"]]
        parts = []
        if c["wastage_pct"] is not None:
            parts.append(f"Chain wastage is {'within' if c['wastage_pct'] <= t['wastage_pct_of_sales_warn'] else 'above'} "
                         f"the {t['wastage_pct_of_sales_warn']}% limit")
        if over:
            parts.append(f"{len(over)} outlet{'s' if len(over) > 1 else ''} over it")
        gaps = c["status"]["Blocking"] + c["status"]["Missing"]
        if gaps:
            parts.append(f"{gaps} outlet{'s' if gaps > 1 else ''} not counted")
        return "; ".join(parts) + "." if parts else ""

    def data_quality(self):
        """'Can we trust this week's numbers?': outlets by status, and what each status means for the totals. This
        comes before any performance slide, so the meeting knows how complete the figures are before discussing
        them.
        """
        c = self.chain
        st = c["status"]
        s = self._content("Can we trust this week's numbers?",
                          f"{st['OK']} of {c['outlets']} outlets are clean; the rest are provisional, blocked or missing.",
                          "Blocked files are left out entirely until the outlet resends. Provisional outlets are "
                          "counted, but their held entries aren't, until HQ accepts or rejects them.")
        cd = CategoryChartData()
        labels = ["OK", "Provisional", "Blocking", "Missing"]
        cd.categories = labels
        cd.add_series("Outlets", [st[x] for x in labels])
        chart = s.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, Inches(0.5), Inches(1.7), Inches(5.6), Inches(5.0),
                                   cd).chart
        chart.has_title = False
        chart.font.name, chart.font.size = BODY_FONT, Pt(13)
        chart.has_legend = True
        chart.legend.position, chart.legend.include_in_layout = XL_LEGEND_POSITION.BOTTOM, False
        plot = chart.plots[0]
        plot.has_data_labels = True
        plot.data_labels.font.size, plot.data_labels.font.bold = Pt(14), True
        plot.data_labels.font.color.rgb = WHITE
        plot.data_labels.number_format, plot.data_labels.number_format_is_linked = '0;;;', False   # hide zeros
        for i, col in enumerate((GREEN, AMBER, RED, GREY)):
            pt = plot.series[0].points[i]
            pt.format.fill.solid()
            pt.format.fill.fore_color.rgb = col
        names = self.cfg["error_names"]
        files = primary_files(self.v)
        lines = []
        for k in self.kpis:
            if k["status"] == "Missing":
                lines.append(f"{k['code']} {k['name']}: no file received")
            elif k["status"] == "Blocking":
                f = files[k["code"]]
                errs = sorted({e.error for e in self.v.exceptions if e.file == f.path.name and e.severity == "Blocking"})
                why = ", ".join(names.get(e, "") for e in errs[:2]).lower() or "too many entries on hold"
                lines.append(f"{k['code']} {k['name']}: {why}")
        extra = self.chain.get("extra_files") or []
        if extra:
            lines.append(f"Ignored: {len(extra)} extra cop{'y' if len(extra) == 1 else 'ies'} of an outlet's file "
                         f"({', '.join(extra[:3])}); the outlet's main file is counted")
        if not lines:
            lines = ["Every outlet's file was usable."]
        lines = lines[:7] + ([f"... and {len(lines) - 7} more (see the consolidated workbook)"] if len(lines) > 7 else [])
        _text(s, Inches(6.6), Inches(1.8), Inches(6.1), Inches(0.5), "Not counted this week", 18, True, ESPRESSO)
        _bullets(s, Inches(6.6), Inches(2.4), Inches(6.1), Inches(3.6), lines, 15)
        prov = [self._label(k) for k in self.kpis if k["status"] == "Provisional"]
        if prov:
            _text(s, Inches(6.6), Inches(6.05), Inches(6.1), Inches(0.8),
                  f"Provisional ({len(prov)}): {', '.join(prov[:12])}{' ...' if len(prov) > 12 else ''}", 13,
                  colour=MUTED)

    def ranking(self, key, title, kicker_fn, limit=None, lowest=False, fmt='0.00"%"', notes="", panel=None,
                absolute=False):
        """A 'top 10' slide for one measure: a bar chart of the outlets that most need attention, red where over
        the limit, plus a chain panel. The deck is for HQ's management meeting, where named outlets are needed
        to decide actions. Branch notes never show rankings. 'absolute' sorts by size either way, for stock
        variance where large negative values matter too.
        """
        live = [k for k in self.kpis if k["live"] and k.get(key) is not None]
        if not live:
            return
        live.sort(key=lambda k: abs(k[key]) if absolute else k[key], reverse=not lowest)
        top = live[:10]
        colours = [RED if limit and limit(k[key]) else CARAMEL for k in top]
        s = self._content(title, kicker_fn(live), notes)
        self._bar(s, Inches(0.5), Inches(1.7), Inches(7.6), Inches(5.2), [self._label(k) for k in top],
                  [k[key] for k in top], colours, fmt)
        if panel:
            big, label, lines = panel(live)
            self._panel(s, Inches(8.5), Inches(1.9), Inches(4.2), Inches(4.6), big, label, lines)

    def escalations(self):
        """Incidents escalated to area managers (#20, #21), with outlet, area and what happened, or an explicit
        'None'. Escalations don't block figures, so they get their own slide to make sure they are seen.
        """
        names = self.cfg["error_names"]
        esc = [e for e in self.v.exceptions if e.error in (20, 21)]
        s = self._content("Incidents escalated to area managers",
                          f"{len(esc)} this week: every food-safety incident, and any serious one with no action taken.",
                          "Escalations are Warnings: the outlet's figures still count. Each one goes to the outlet's "
                          "area manager, as set in config.yaml.")
        if not esc:
            self._panel(s, Inches(0.6), Inches(2.0), Inches(6.0), Inches(3.0), "None", "escalations this week",
                        ["No food-safety incidents, and every serious incident has an action."])
            return
        areas = {k["code"]: k["area"] for k in self.kpis}
        rows = [(e.outlet, areas.get(e.outlet, ""), names.get(e.error, ""), e.detail) for e in esc[:9]]
        tbl = s.shapes.add_table(len(rows) + 1, 4, Inches(0.6), Inches(1.8), Inches(12.1),
                                 Inches(0.45 * (len(rows) + 1))).table
        widths = [1.1, 1.2, 3.4, 6.4]
        for i, wdt in enumerate(widths):
            tbl.columns[i].width = Inches(wdt)
        for j, h in enumerate(["Outlet", "Area", "Escalation", "What happened"]):
            cell = tbl.cell(0, j)
            cell.fill.solid()
            cell.fill.fore_color.rgb = ESPRESSO
            cell.text = h
            r = cell.text_frame.paragraphs[0].runs[0]
            r.font.bold, r.font.size, r.font.color.rgb, r.font.name = True, Pt(14), WHITE, BODY_FONT
        for i, row in enumerate(rows, 1):
            for j, val in enumerate(row):
                cell = tbl.cell(i, j)
                cell.fill.solid()
                cell.fill.fore_color.rgb = CARD if i % 2 else WHITE
                cell.text = str(val)
                r = cell.text_frame.paragraphs[0].runs[0]
                r.font.size, r.font.color.rgb, r.font.name = Pt(13), INK, BODY_FONT
        if len(esc) > 9:
            _text(s, Inches(0.6), Inches(6.5), Inches(12), Inches(0.4),
                  f"... and {len(esc) - 9} more on the Exceptions sheet of the consolidated workbook.", 13, colour=MUTED)

    def trend(self):
        """Chain wastage and productivity over the last weeks. Skipped with fewer than two weeks of history,
        because a trend of one point would mislead. The notes explain that earlier weeks are re-validated from
        their files, and that HQ decisions apply only to the current week.
        """
        if len(self.hist) < 2:
            return
        weeks = [f"{h['week']:%d %b}" for h in self.hist]
        s = self._content(f"The last {len(self.hist)} weeks",
                          "Chain figures from each week's validated files (blocked files excluded).",
                          "Each week is re-validated from the files in the folder, so a resubmitted file updates its "
                          "week. HQ decisions are applied to the current week only.")
        for i, (key, label, fmt) in enumerate((("wastage_pct", "Wastage, % of sales", '0.00"%"'),
                                               ("median_splh", "Median sales per labour hour (S$)", '"S$"0'))):
            vals = [h.get(key) for h in self.hist]
            if any(x is None for x in vals):
                continue
            cd = CategoryChartData()
            cd.categories = weeks
            cd.add_series(label, vals)
            x = Inches(0.6 + i * 6.25)
            _text(s, x, Inches(1.75), Inches(5.9), Inches(0.4), label, 16, True, ESPRESSO)
            chart = s.shapes.add_chart(XL_CHART_TYPE.LINE_MARKERS, x, Inches(2.2), Inches(5.9), Inches(4.4),
                                       cd).chart
            chart.has_legend, chart.has_title = False, False
            chart.font.name, chart.font.size = BODY_FONT, Pt(12)
            plot = chart.plots[0]
            plot.has_data_labels = True
            plot.data_labels.number_format, plot.data_labels.number_format_is_linked = fmt, False
            plot.data_labels.position = XL_LABEL_POSITION.ABOVE
            ser = plot.series[0]
            ser.smooth = False
            ser.format.line.color.rgb, ser.format.line.width = CARAMEL, Pt(3)
            ser.marker.format.fill.solid()
            ser.marker.format.fill.fore_color.rgb = ESPRESSO
            va = chart.value_axis
            va.has_major_gridlines = True
            va.major_gridlines.format.line.color.rgb = RGBColor(0xE6, 0xE0, 0xDA)
            va.tick_labels.font.size = Pt(11)
            va.format.line.fill.background()
            # Axis from zero: a truncated axis would make a 0.1-point wobble look like a crash.
            top = max(vals) * 1.25
            if key == "wastage_pct":                       # show the limit's scale too
                top = max(top, self.cfg["thresholds"]["wastage_pct_of_sales_warn"] * 1.1)
            va.minimum_scale, va.maximum_scale = 0, top
            va.tick_labels.number_format, va.tick_labels.number_format_is_linked = fmt, False

    def actions(self):
        """This week's actions, generated from the exceptions and thresholds: outlets to chase, held entries for HQ
        to decide, escalations to close, wastage and stock to review, and unusual patterns to ask about. Owners
        and dates are left for the meeting to agree, because assigning them is a human decision, not the app's.
        """
        c, t = self.chain, self.cfg["thresholds"]
        s = self._slide(dark=True)
        _text(s, Inches(0.9), Inches(0.7), Inches(11.5), Inches(0.9), "This week's actions", 36, True, WHITE,
              HEAD_FONT)
        items = []
        chase = [k["code"] for k in self.kpis if k["status"] in ("Blocking", "Missing")]
        if chase:
            items.append(f"Chase {len(chase)} outlet{'s' if len(chase) > 1 else ''} for a usable report: "
                         f"{', '.join(chase[:8])}{' ...' if len(chase) > 8 else ''}.")
        if c["open_holds"]:
            items.append(f"Decide on {c['open_holds']} held "
                         f"{'entry' if c['open_holds'] == 1 else 'entries'} (HQ decision column, consolidated workbook), "
                         "then re-run to finalise the figures.")
        if c["escalations"]:
            items.append(f"Area managers to close {c['escalations']} escalated incident"
                         f"{'s' if c['escalations'] > 1 else ''}.")
        over = sorted((k for k in self.kpis if k["live"] and (k.get("wastage_pct") or 0) > t["wastage_pct_of_sales_warn"]),
                      key=lambda k: -k["wastage_pct"])
        if over:
            items.append(f"Review wastage at {', '.join(k['code'] for k in over[:5])} "
                         f"(above {t['wastage_pct_of_sales_warn']}% of sales).")
        stock = sorted((k for k in self.kpis if k["live"] and abs(k.get("unexplained_pct") or 0) >
                        t["unexplained_variance_pct"]), key=lambda k: -abs(k["unexplained_pct"])) \
            if self.v.tier2 else []                       # a setup without a stock take has no such check
        if stock:
            items.append(f"Check stock counts and portioning at {', '.join(k['code'] for k in stock[:5])} "
                         "(unexplained usage).")
        findings = getattr(self.v, "findings", None) or []
        if findings:
            codes = list(dict.fromkeys(f.outlet for f in findings))
            items.append(f"Ask {', '.join(codes[:5])}{' ...' if len(codes) > 5 else ''} about figures that pass every "
                         "rule but are unusual (workbook: Unusual patterns).")
        if not items:
            items = ["No follow-ups: every outlet reported cleanly and within the limits."]
        _bullets(s, Inches(0.9), Inches(1.9), Inches(11.5), Inches(4.8), items, 20, WHITE)
        s.notes_slide.notes_text_frame.text = ("Generated from this week's exceptions and thresholds. Owners and "
                                               "dates are for the meeting to agree.")

    def build(self, path: Path) -> Path:
        """Add the slides in meeting order and save. Optional slides follow the data: stock only with stock-take
        sheets, escalations only with incident logs. A save refused because the file is open in PowerPoint gives
        a plain message telling HQ what to do.
        """
        t = self.cfg["thresholds"]
        self.title()
        self.five_numbers()
        self.data_quality()
        lim = t["wastage_pct_of_sales_warn"]
        self.ranking("wastage_pct", "Wastage: the 10 highest outlets",
                     lambda live: f"Red = above the {lim}% limit. {sum(k['wastage_pct'] > lim for k in live)} of "
                                  f"{len(live)} counted outlets are over it.",
                     limit=lambda x: x > lim,
                     notes="Wastage cost is priced by HQ from the item master; held entries aren't counted.",
                     panel=lambda live: (f"{self.chain['wastage_pct']:.2f}%", "chain wastage, % of sales",
                                         [f"Limit: {lim}% of sales",
                                          f"Over the limit: {sum(k['wastage_pct'] > lim for k in live)} outlets",
                                          f"Wastage this week: S${self.chain['wastage']:,.0f}"]))
        med, band = self.chain["median_splh"], t["splh_outlier_pct"]
        if med:
            self.ranking("splh", "Productivity: the 10 lowest sales per labour hour",
                         lambda live: f"Red = more than {band}% below the chain median of S${med:.0f}.",
                         limit=lambda x: x < med * (1 - band / 100), lowest=True, fmt='"S$"0',
                         notes="Sales per labour hour = POS net sales / actual hours. Outlets with a day of missing "
                               "hours are excluded from the outlier test.",
                         panel=lambda live: (f"S${med:.0f}", "chain median", [
                             f"Highest: {max(live, key=lambda k: k['splh'])['code']} "
                             f"(S${max(k['splh'] for k in live):.0f})",
                             f"Lowest: {min(live, key=lambda k: k['splh'])['code']} "
                             f"(S${min(k['splh'] for k in live):.0f})"]))
        if self.v.tier2:
            ul = t["unexplained_variance_pct"]
            self.ranking("unexplained_pct", "Stock: the 10 largest unexplained usages",
                         lambda live: f"Stock used beyond what sales and logged wastage explain. Red = over {ul}% "
                                      "of sales.",
                         limit=lambda x: abs(x) > ul, absolute=True,
                         notes="Unexplained = actual usage (opening + received - closing) - recipes x items sold - "
                               "logged wastage. Large values point to unlogged waste, over-portioning or theft; "
                               "large negative values usually mean a counting or delivery-entry error.",
                         panel=lambda live: (f"{self.chain['act_fc']:.1f}%" if self.chain.get("act_fc") else "-",
                                             "chain actual food cost", [
                             f"Over {ul}%: {sum(abs(k['unexplained_pct']) > ul for k in live)} outlets",
                             f"Band: {t['food_cost_band'][0]}-{t['food_cost_band'][1]}% of sales"]))
        if self.v.tier3:
            self.escalations()
        self.trend()
        self.actions()
        path = Path(path)
        path.parent.mkdir(parents=True, exist_ok=True)
        try:
            self.prs.save(path)
        except PermissionError:
            raise PermissionError(f"Can't save {path.name}: it is probably open in PowerPoint. Close it and try "
                                  "again.") from None
        log.info("Flash deck written: %s (%d slides)", path, self.n)
        return path


def deck_path(out_dir: Path, week: dt.date) -> Path:
    """Where the week's deck goes: flash_deck_<YYYYMMDD>.pptx in the reports folder, one per week."""
    return Path(out_dir) / f"flash_deck_{week:%Y%m%d}.pptx"


def build_deck(v, path: Path, hist: list[dict] | None = None) -> Path:
    """Build the week's deck (the entry point other modules call). `hist` is the chain history for the trend slide,
    passed in so the deck uses the same history as the rest of the run.
    """
    return Deck(v, hist).build(path)
