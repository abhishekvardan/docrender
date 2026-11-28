"""Sample-document generators for the docrender demo.

These deliberately use *different* producers from the JS fixture generator in scripts/make-fixtures.ts
(python-docx, openpyxl, python-pptx, reportlab, odfpy, hand-written RTF/EPUB), so the demo exercises
markup the unit tests have never seen. python-pptx and python-docx start from Microsoft-authored
default templates, so their theme, master and style parts are real Office output.

Each generator returns bytes. `generate_all(out_dir, scale)` writes the whole set and returns metadata.
"""
from __future__ import annotations

import csv
import datetime as dt
import io
import json
import math
import random
import zipfile
from dataclasses import dataclass, asdict
from pathlib import Path

from PIL import Image, ImageDraw

RNG = random.Random(42)
REGIONS = ["North", "South", "East", "West", "Central"]
PRODUCTS = ["Atlas", "Borealis", "Cirrus", "Dynamo", "Ember", "Fjord"]
LOREM = (
    "Quarterly performance exceeded the plan in four of five regions. Margin expansion came from "
    "procurement savings and a richer product mix, partly offset by freight costs. The board approved "
    "an accelerated rollout of the Cirrus line and a review of the Central region distribution model."
)


@dataclass
class Sample:
    file: str
    group: str
    title: str
    producer: str
    exercises: str
    size: int = 0


# --------------------------------------------------------------------------------------------- assets

def chart_png(w: int = 900, h: int = 420) -> bytes:
    """A small bar chart drawn with PIL, used as an embedded raster image."""
    img = Image.new("RGB", (w, h), "white")
    d = ImageDraw.Draw(img)
    vals = [RNG.randint(30, 100) for _ in range(8)]
    bw = (w - 80) // len(vals)
    colors = ["#4472C4", "#ED7D31", "#A5A5A5", "#FFC000", "#5B9BD5", "#70AD47", "#264478", "#9E480E"]
    d.line([(50, 20), (50, h - 40), (w - 20, h - 40)], fill="#444", width=2)
    for i, v in enumerate(vals):
        x0 = 60 + i * bw
        y0 = h - 40 - int((h - 80) * v / 100)
        d.rectangle([x0, y0, x0 + bw - 14, h - 41], fill=colors[i % len(colors)])
        d.text((x0 + 4, y0 - 14), str(v), fill="#222")
        d.text((x0 + 4, h - 32), f"Q{i % 4 + 1}", fill="#222")
    buf = io.BytesIO()
    img.save(buf, "PNG")
    return buf.getvalue()


def photo_jpeg(w: int = 800, h: int = 500) -> bytes:
    """A gradient 'landscape' JPEG (exercises JPEG decode + crop)."""
    img = Image.new("RGB", (w, h))
    px = img.load()
    for y in range(h):
        for x in range(w):
            sky = y < h * 0.6
            px[x, y] = (int(90 + 80 * y / h), int(140 + 60 * y / h), 230) if sky else (
                int(60 + 40 * math.sin(x / 40)), int(120 + 30 * y / h), 70)
    d = ImageDraw.Draw(img)
    d.ellipse([w - 180, 40, w - 90, 130], fill=(255, 220, 120))
    d.polygon([(0, int(h * .6)), (220, int(h * .3)), (420, int(h * .6))], fill=(110, 110, 130))
    d.polygon([(300, int(h * .6)), (560, int(h * .25)), (800, int(h * .6))], fill=(90, 95, 120))
    buf = io.BytesIO()
    img.save(buf, "JPEG", quality=85)
    return buf.getvalue()


def sales_rows(n: int):
    start = dt.date(2025, 1, 1)
    for i in range(n):
        units = RNG.randint(1, 400)
        price = round(RNG.uniform(9, 480), 2)
        yield {
            "Order": f"SO-{100000 + i}",
            "Date": start + dt.timedelta(days=i % 365),
            "Region": RNG.choice(REGIONS),
            "Product": RNG.choice(PRODUCTS),
            "Units": units,
            "Price": price,
            "Revenue": round(units * price, 2),
            "Margin": round(RNG.uniform(-0.08, 0.42), 4),
        }


# ---------------------------------------------------------------------------------------------- DOCX

def make_docx() -> bytes:
    from docx import Document
    from docx.enum.section import WD_ORIENT
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_COLOR_INDEX
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Cm, Inches, Pt, RGBColor

    doc = Document()
    sec = doc.sections[0]
    sec.left_margin = sec.right_margin = Cm(2.2)

    def field(par, instr: str, placeholder: str = "1"):
        run = par.add_run()
        for tag, attr in (("w:fldChar", "begin"), ("w:instrText", instr), ("w:fldChar", "separate")):
            e = OxmlElement(tag)
            if tag == "w:fldChar":
                e.set(qn("w:fldCharType"), attr)
            else:
                e.set(qn("xml:space"), "preserve")
                e.text = attr
            run._r.append(e)
        t = OxmlElement("w:t"); t.text = placeholder; run._r.append(t)
        end = OxmlElement("w:fldChar"); end.set(qn("w:fldCharType"), "end"); run._r.append(end)

    def hyperlink(par, url: str, text: str):
        rid = par.part.relate_to(url, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink", is_external=True)
        h = OxmlElement("w:hyperlink"); h.set(qn("r:id"), rid)
        r = OxmlElement("w:r"); rpr = OxmlElement("w:rPr")
        st = OxmlElement("w:rStyle"); st.set(qn("w:val"), "Hyperlink"); rpr.append(st)
        c = OxmlElement("w:color"); c.set(qn("w:val"), "0563C1"); rpr.append(c)
        u = OxmlElement("w:u"); u.set(qn("w:val"), "single"); rpr.append(u)
        r.append(rpr); t = OxmlElement("w:t"); t.text = text; r.append(t); h.append(r)
        par._p.append(h)

    def shade(cell, hex_fill: str):
        tcpr = cell._tc.get_or_add_tcPr()
        s = OxmlElement("w:shd"); s.set(qn("w:val"), "clear"); s.set(qn("w:color"), "auto"); s.set(qn("w:fill"), hex_fill)
        tcpr.append(s)

    # header / footer with page number field
    hp = sec.header.paragraphs[0]
    hp.text = "Northwind Holdings · FY2025 Annual Review"
    hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    fp = sec.footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fp.add_run("Page ")
    field(fp, "PAGE")
    fp.add_run(" of ")
    field(fp, "NUMPAGES", "4")

    doc.add_heading("FY2025 Annual Review", 0)
    p = doc.add_paragraph()
    p.add_run("Prepared for the Board of Directors · ").italic = True
    p.add_run(dt.date(2026, 2, 14).strftime("%d %B %Y")).bold = True

    doc.add_heading("1. Executive summary", 1)
    p = doc.add_paragraph(LOREM + " ")
    r = p.add_run("Net revenue grew 18.4%")
    r.bold = True; r.font.color.rgb = RGBColor(0x1F, 0x6F, 0x3F)
    p.add_run(", while operating costs grew only ")
    r = p.add_run("6.1%"); r.font.highlight_color = WD_COLOR_INDEX.YELLOW
    p.add_run(". Details are available on the ")
    hyperlink(p, "https://example.org/investors", "investor portal")
    p.add_run(".")

    doc.add_heading("1.1 Highlights", 2)
    for t in ["Record revenue in the North and East regions", "Cirrus launched in 14 markets", "Free cash flow of $48.2M"]:
        doc.add_paragraph(t, style="List Bullet")
    doc.add_paragraph("Sub-point: logistics renegotiated with two carriers", style="List Bullet 2")
    doc.add_heading("1.2 Priorities for FY2026", 2)
    for t in ["Expand Central distribution", "Retire the Atlas v1 platform", "Reduce freight cost per unit by 9%"]:
        doc.add_paragraph(t, style="List Number")

    doc.add_heading("2. Regional results", 1)
    table = doc.add_table(rows=1, cols=5)
    table.style = "Light Grid Accent 1"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, h in enumerate(["Region", "Revenue ($M)", "Growth", "Margin", "Status"]):
        table.rows[0].cells[i].text = h
    data = [("North", 84.2, "21.0%", "31.2%", "Ahead"), ("South", 61.7, "9.4%", "27.8%", "On plan"),
            ("East", 77.9, "24.6%", "33.1%", "Ahead"), ("West", 58.3, "12.2%", "25.0%", "On plan"),
            ("Central", 40.1, "-3.5%", "18.9%", "Behind")]
    for row in data:
        cells = table.add_row().cells
        for i, v in enumerate(row):
            cells[i].text = f"{v:.1f}" if isinstance(v, float) else str(v)
            if i > 0:
                cells[i].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
        shade(cells[4], {"Ahead": "C6EFCE", "On plan": "FFEB9C", "Behind": "FFC7CE"}[row[4]])
    total = table.add_row().cells
    merged = total[0].merge(total[1])
    merged.text = "Total: $322.2M"
    merged.paragraphs[0].runs[0].bold = True
    total[2].merge(total[4]).text = "Merged cell spanning three columns"

    doc.add_paragraph()
    doc.add_paragraph("Figure 1 – Quarterly units by product family", style="Caption")
    doc.add_picture(io.BytesIO(chart_png()), width=Inches(5.8))

    doc.add_heading("3. Operations", 1)
    q = doc.add_paragraph("“Our supply chain is now a competitive advantage, not a constraint.”", style="Intense Quote")
    q.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for _ in range(3):
        par = doc.add_paragraph(LOREM)
        par.paragraph_format.first_line_indent = Cm(0.8)
        par.paragraph_format.space_after = Pt(8)
        par.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p = doc.add_paragraph()
    p.add_run("Mixed formatting: ")
    p.add_run("bold ").bold = True
    p.add_run("italic ").italic = True
    p.add_run("underline ").underline = True
    s = p.add_run("strike "); s.font.strike = True
    s = p.add_run("SMALL CAPS "); s.font.small_caps = True
    s = p.add_run("H"); p.add_run("2")
    sub = p.add_run("O"); sub.font.subscript = False
    s = p.add_run(" E=mc"); x = p.add_run("2"); x.font.superscript = True
    s = p.add_run("  Georgia 14pt"); s.font.name = "Georgia"; s.font.size = Pt(14)
    s = p.add_run("  Courier"); s.font.name = "Courier New"
    p.add_run().add_break(WD_BREAK.PAGE)

    # landscape section with a wide table
    new = doc.add_section()
    new.orientation = WD_ORIENT.LANDSCAPE
    new.page_width, new.page_height = sec.page_height, sec.page_width
    doc.add_heading("Appendix A – Monthly detail (landscape section)", 1)
    months = [dt.date(2025, m, 1).strftime("%b") for m in range(1, 13)]
    wide = doc.add_table(rows=1, cols=13)
    wide.style = "Medium Shading 1 Accent 2"
    wide.rows[0].cells[0].text = "Product"
    for i, m in enumerate(months):
        wide.rows[0].cells[i + 1].text = m
    for prod in PRODUCTS:
        c = wide.add_row().cells
        c[0].text = prod
        for i in range(12):
            c[i + 1].text = str(RNG.randint(40, 990))
    doc.add_paragraph()
    doc.add_paragraph("End of document.", style="Subtitle")
    doc.core_properties.title = "FY2025 Annual Review"
    doc.core_properties.author = "docrender demo (python-docx)"
    doc.core_properties.subject = "Sample document"
    buf = io.BytesIO(); doc.save(buf)
    return buf.getvalue()


# ---------------------------------------------------------------------------------------------- XLSX

def make_xlsx(rows: int = 5000) -> bytes:
    from openpyxl import Workbook
    from openpyxl.chart import BarChart, LineChart, PieChart, Reference
    from openpyxl.comments import Comment
    from openpyxl.drawing.image import Image as XLImage
    from openpyxl.formatting.rule import CellIsRule, ColorScaleRule, DataBarRule
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    thin = Side(style="thin", color="BFBFBF")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    head_fill = PatternFill("solid", fgColor="1F4E78")
    head_font = Font(bold=True, color="FFFFFF")

    # --- Summary sheet
    ws = wb.active
    ws.title = "Summary"
    ws.sheet_properties.tabColor = "1F4E78"
    ws.merge_cells("A1:F1")
    ws["A1"] = "Regional performance – FY2025"
    ws["A1"].font = Font(size=18, bold=True, color="1F4E78")
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 34
    ws["A2"] = "Generated"
    ws["B2"] = dt.datetime(2026, 2, 14, 9, 30)
    ws["B2"].number_format = "dddd, mmmm d, yyyy h:mm AM/PM"
    hdr = ["Region", "Q1", "Q2", "Q3", "Q4", "Total", "Growth", "Share"]
    for c, h in enumerate(hdr, 1):
        cell = ws.cell(row=4, column=c, value=h)
        cell.fill, cell.font, cell.border = head_fill, head_font, box
        cell.alignment = Alignment(horizontal="center")
    grand = 0.0
    region_rows = []
    for r, reg in enumerate(REGIONS, 5):
        q = [RNG.randint(8_000_000, 24_000_000) for _ in range(4)]
        region_rows.append((reg, q))
        grand += sum(q)
    for r, (reg, q) in enumerate(region_rows, 5):
        ws.cell(row=r, column=1, value=reg).border = box
        for i, v in enumerate(q):
            c = ws.cell(row=r, column=2 + i, value=v)
            c.number_format = '_($* #,##0_);_($* (#,##0);_($* "-"_);_(@_)'
            c.border = box
        # Write the value AND keep it as a literal (openpyxl cannot compute formula caches).
        t = ws.cell(row=r, column=6, value=sum(q)); t.number_format = "$#,##0,,\"M\""; t.border = box; t.font = Font(bold=True)
        g = ws.cell(row=r, column=7, value=round(RNG.uniform(-0.06, 0.28), 4)); g.number_format = "0.0%;[Red]-0.0%"; g.border = box
        s = ws.cell(row=r, column=8, value=sum(q) / grand); s.number_format = "0.0%"; s.border = box
    ws.conditional_formatting.add("B5:E9", ColorScaleRule(start_type="min", start_color="F8696B", mid_type="percentile", mid_value=50, mid_color="FFEB84", end_type="max", end_color="63BE7B"))
    ws.conditional_formatting.add("H5:H9", DataBarRule(start_type="min", end_type="max", color="5B9BD5"))
    ws.conditional_formatting.add("G5:G9", CellIsRule(operator="lessThan", formula=["0"], font=Font(color="9C0006", bold=True), fill=PatternFill("solid", bgColor="FFC7CE")))
    ws["A11"] = "Note"
    ws["B11"] = "Totals are stored as values; colour scale, data bars and a negative-growth rule are conditional formats."
    ws["B11"].alignment = Alignment(wrap_text=True, vertical="top")
    ws.merge_cells("B11:H12")
    ws.row_dimensions[11].height = 30
    ws["A1"].comment = Comment("Title merged across A1:F1", "docrender")
    ws["A13"] = "Docs"
    ws["B13"] = "Open the docrender README"
    ws["B13"].hyperlink = "https://example.org/docrender"
    ws["B13"].font = Font(color="0563C1", underline="single")
    ws["J4"] = "Rotated"
    ws["J4"].alignment = Alignment(text_rotation=45)
    ws["K4"] = "Indented text"
    ws["K4"].alignment = Alignment(indent=2)
    ws.column_dimensions["A"].width = 14
    for col in "BCDEF":
        ws.column_dimensions[col].width = 15
    ws.column_dimensions["G"].width = 10
    ws.column_dimensions["H"].width = 12
    ws.freeze_panes = "B5"

    bar = BarChart(); bar.type = "col"; bar.grouping = "clustered"; bar.title = "Quarterly revenue by region"
    bar.y_axis.title = "USD"; bar.add_data(Reference(ws, min_col=2, max_col=5, min_row=4, max_row=9), titles_from_data=True)
    bar.set_categories(Reference(ws, min_col=1, min_row=5, max_row=9)); bar.width, bar.height = 18, 8
    ws.add_chart(bar, "A15")
    pie = PieChart(); pie.title = "Share of total"
    pie.add_data(Reference(ws, min_col=6, min_row=4, max_row=9), titles_from_data=True)
    pie.set_categories(Reference(ws, min_col=1, min_row=5, max_row=9)); pie.width, pie.height = 11, 8
    ws.add_chart(pie, "J15")

    # --- Data sheet (large)
    ds = wb.create_sheet("Orders")
    cols = ["Order", "Date", "Region", "Product", "Units", "Price", "Revenue", "Margin"]
    ds.append(cols)
    for c in range(1, len(cols) + 1):
        cell = ds.cell(row=1, column=c); cell.fill, cell.font = head_fill, head_font
    for r in sales_rows(rows):
        ds.append([r[c] for c in cols])
    fmts = {2: "yyyy-mm-dd", 6: "#,##0.00", 7: "[$$-409]#,##0.00", 8: "0.00%"}
    for col, f in fmts.items():
        for (cell,) in ds.iter_rows(min_row=2, max_row=rows + 1, min_col=col, max_col=col):
            cell.number_format = f
    for i, w in enumerate([12, 12, 10, 11, 8, 10, 14, 9], 1):
        ds.column_dimensions[get_column_letter(i)].width = w
    ds.freeze_panes = "A2"
    ds.auto_filter.ref = f"A1:H{rows + 1}"
    ds.conditional_formatting.add(f"H2:H{rows + 1}", CellIsRule(operator="lessThan", formula=["0"], font=Font(color="C00000")))

    # --- Trend sheet with a line chart + image
    ts = wb.create_sheet("Trend")
    ts.append(["Month", "Atlas", "Cirrus", "Ember"])
    for m in range(1, 13):
        ts.append([dt.date(2025, m, 1), RNG.randint(200, 600), 100 + m * 40 + RNG.randint(-30, 30), RNG.randint(150, 350)])
    for (c,) in ts.iter_rows(min_row=2, max_row=13, min_col=1, max_col=1):
        c.number_format = "mmm yy"
    line = LineChart(); line.title = "Units per month"; line.y_axis.title = "Units"
    line.add_data(Reference(ts, min_col=2, max_col=4, min_row=1, max_row=13), titles_from_data=True)
    line.set_categories(Reference(ts, min_col=1, min_row=2, max_row=13)); line.width, line.height = 16, 8
    ts.add_chart(line, "F2")
    img = XLImage(io.BytesIO(chart_png(480, 240))); ts.add_image(img, "F20")
    ts.column_dimensions["E"].hidden = True

    # --- Formats sheet: number-format torture test
    fs = wb.create_sheet("Formats")
    fs.append(["Format code", "Value", "Rendered"])
    samples = [
        ("General", 1234.5678), ("0.00", 3.14159), ("#,##0", 1234567), ("0.00E+00", 0.000123),
        ("# ?/?", 0.75), ("# ??/??", 3.1415), ("0%", 0.256), ("$#,##0.00_);($#,##0.00)", -1234.5),
        ("[Blue]#,##0;[Red]-#,##0;\"zero\"", -42), ("[Blue]#,##0;[Red]-#,##0;\"zero\"", 0),
        ("yyyy-mm-dd hh:mm:ss", dt.datetime(2025, 7, 4, 13, 5, 9)), ("[h]:mm", 1.75), ("mmm d, yyyy", dt.date(1900, 3, 1)),
        ("@\" units\"", "128"), ("000-00-0000", 123456789), ("[>=1000000]0.0,,\"M\";[>=1000]0.0,\"K\";0", 2_500_000),
    ]
    for code, v in samples:
        fs.append([code, v, v])
        fs.cell(row=fs.max_row, column=3).number_format = code
    fs.column_dimensions["A"].width = 38; fs.column_dimensions["B"].width = 22; fs.column_dimensions["C"].width = 24

    hidden = wb.create_sheet("Hidden"); hidden["A1"] = "This sheet is hidden"; hidden.sheet_state = "hidden"
    wb.properties.title = "FY2025 workbook"; wb.properties.creator = "docrender demo (openpyxl)"
    buf = io.BytesIO(); wb.save(buf)
    return buf.getvalue()


# ---------------------------------------------------------------------------------------------- PPTX

def make_pptx() -> bytes:
    from pptx import Presentation
    from pptx.chart.data import CategoryChartData, XyChartData
    from pptx.dml.color import RGBColor
    from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
    from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
    from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
    from pptx.util import Emu, Inches, Pt

    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    L = prs.slide_layouts

    s = prs.slides.add_slide(L[0])
    s.shapes.title.text = "Northwind FY2025"
    s.placeholders[1].text = "Board presentation · generated by python-pptx"
    s.notes_slide.notes_text_frame.text = "Welcome everyone. This deck exercises layouts, charts, tables and shapes."

    s = prs.slides.add_slide(L[1])
    s.shapes.title.text = "Agenda"
    tf = s.placeholders[1].text_frame
    tf.text = "Results"
    for txt, lvl in [("Revenue and margin", 1), ("Regional detail", 1), ("Operations", 0), ("Supply chain", 1), ("Freight renegotiation", 2), ("Outlook", 0)]:
        p = tf.add_paragraph(); p.text = txt; p.level = lvl

    s = prs.slides.add_slide(L[5])
    s.shapes.title.text = "Revenue by quarter"
    cd = CategoryChartData(); cd.categories = ["Q1", "Q2", "Q3", "Q4"]
    for reg in REGIONS[:4]:
        cd.add_series(reg, [RNG.randint(10, 30) for _ in range(4)])
    gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.6), Inches(1.5), Inches(7.6), Inches(5.4), cd)
    ch = gf.chart; ch.has_legend = True; ch.legend.position = XL_LEGEND_POSITION.BOTTOM; ch.legend.include_in_layout = False
    pd = CategoryChartData(); pd.categories = PRODUCTS[:4]; pd.add_series("Mix", (38, 27, 21, 14))
    pg = s.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, Inches(8.4), Inches(1.5), Inches(4.4), Inches(5.4), pd)
    pg.chart.has_legend = True; pg.chart.legend.position = XL_LEGEND_POSITION.BOTTOM
    pg.chart.plots[0].has_data_labels = True

    s = prs.slides.add_slide(L[5])
    s.shapes.title.text = "Trends"
    ld = CategoryChartData(); ld.categories = [dt.date(2025, m, 1).strftime("%b") for m in range(1, 13)]
    ld.add_series("Cirrus", [100 + m * 35 + RNG.randint(-20, 20) for m in range(12)])
    ld.add_series("Atlas", [420 - m * 12 + RNG.randint(-20, 20) for m in range(12)])
    lc = s.shapes.add_chart(XL_CHART_TYPE.LINE_MARKERS, Inches(0.6), Inches(1.5), Inches(6.2), Inches(5.4), ld).chart
    lc.has_legend = True; lc.legend.position = XL_LEGEND_POSITION.TOP
    xy = XyChartData(); ser = xy.add_series("Orders")
    for _ in range(40):
        u = RNG.uniform(1, 100); ser.add_data_point(u, u * 2.4 + RNG.uniform(-30, 30))
    s.shapes.add_chart(XL_CHART_TYPE.XY_SCATTER, Inches(7.0), Inches(1.5), Inches(5.8), Inches(5.4), xy)

    s = prs.slides.add_slide(L[5])
    s.shapes.title.text = "Regional scorecard"
    rows, cols = 6, 5
    tbl = s.shapes.add_table(rows, cols, Inches(0.8), Inches(1.6), Inches(11.7), Inches(4.2)).table
    hdrs = ["Region", "Revenue", "Growth", "Margin", "Status"]
    for c, h in enumerate(hdrs):
        tbl.cell(0, c).text = h
    for r, reg in enumerate(REGIONS, 1):
        vals = [reg, f"${RNG.randint(40, 90)}.{RNG.randint(0, 9)}M", f"{RNG.uniform(-5, 25):.1f}%", f"{RNG.uniform(18, 34):.1f}%", RNG.choice(["Ahead", "On plan", "Behind"])]
        for c, v in enumerate(vals):
            cell = tbl.cell(r, c); cell.text = v
            if c == 4:
                cell.fill.solid(); cell.fill.fore_color.rgb = {"Ahead": RGBColor(0xC6, 0xEF, 0xCE), "On plan": RGBColor(0xFF, 0xEB, 0x9C), "Behind": RGBColor(0xFF, 0xC7, 0xCE)}[v]
            if c > 0:
                cell.text_frame.paragraphs[0].alignment = PP_ALIGN.RIGHT

    s = prs.slides.add_slide(L[6])
    title = s.shapes.add_textbox(Inches(0.6), Inches(0.3), Inches(12), Inches(0.9))
    title.text_frame.text = "Shapes, gradients, connectors and rotation"
    title.text_frame.paragraphs[0].runs[0].font.size = Pt(30); title.text_frame.paragraphs[0].runs[0].font.bold = True
    kinds = [MSO_SHAPE.ROUNDED_RECTANGLE, MSO_SHAPE.OVAL, MSO_SHAPE.CHEVRON, MSO_SHAPE.STAR_5_POINT, MSO_SHAPE.HEXAGON,
             MSO_SHAPE.RIGHT_ARROW, MSO_SHAPE.CLOUD, MSO_SHAPE.HEART, MSO_SHAPE.LIGHTNING_BOLT, MSO_SHAPE.DONUT,
             MSO_SHAPE.FLOWCHART_DECISION, MSO_SHAPE.CAN, MSO_SHAPE.CUBE, MSO_SHAPE.WAVE, MSO_SHAPE.BLOCK_ARC, MSO_SHAPE.SMILEY_FACE]
    palette = ["4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47"]
    placed = []
    for i, k in enumerate(kinds):
        x = Inches(0.7 + (i % 8) * 1.55); y = Inches(1.5 + (i // 8) * 2.2)
        sh = s.shapes.add_shape(k, x, y, Inches(1.3), Inches(1.3))
        if i % 3 == 0:
            sh.fill.gradient(); sh.fill.gradient_angle = 45
            sh.fill.gradient_stops[0].color.rgb = RGBColor.from_string(palette[i % 6]); sh.fill.gradient_stops[1].color.rgb = RGBColor.from_string("FFFFFF")
        else:
            sh.fill.solid(); sh.fill.fore_color.rgb = RGBColor.from_string(palette[i % 6])
        sh.line.color.rgb = RGBColor(0x26, 0x26, 0x26); sh.line.width = Pt(1.25)
        if i == 2: sh.rotation = 20
        if i < 8:
            sh.text_frame.text = str(i + 1); sh.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
            sh.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        placed.append(sh)
    for a, b in [(0, 1), (1, 9)]:
        c = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, 0, 0, 0, 0)
        c.begin_connect(placed[a], 3); c.end_connect(placed[b], 1)
        c.line.color.rgb = RGBColor(0xC0, 0x00, 0x00); c.line.width = Pt(2)
    note = s.shapes.add_textbox(Inches(0.7), Inches(6.3), Inches(12), Inches(0.8))
    p = note.text_frame.paragraphs[0]
    for txt, kw in [("Rich text: ", {}), ("bold ", {"bold": True}), ("italic ", {"italic": True}), ("coloured ", {"color": "C00000"}), ("large", {"size": 28})]:
        r = p.add_run(); r.text = txt
        if kw.get("bold"): r.font.bold = True
        if kw.get("italic"): r.font.italic = True
        if kw.get("color"): r.font.color.rgb = RGBColor.from_string(kw["color"])
        if kw.get("size"): r.font.size = Pt(kw["size"])

    s = prs.slides.add_slide(L[8] if len(L) > 8 else L[5])
    if s.shapes.title is not None:
        s.shapes.title.text = "Picture with caption layout"
    pic_ph = next((ph for ph in s.placeholders if ph.placeholder_format.type == 18), None)  # PICTURE
    if pic_ph is not None:
        pic_ph.insert_picture(io.BytesIO(photo_jpeg()))
    else:
        s.shapes.add_picture(io.BytesIO(photo_jpeg()), Inches(1), Inches(1.5), height=Inches(5))
    body = next((ph for ph in s.placeholders if ph.placeholder_format.idx == 2), None)
    if body is not None:
        body.text = "The image is inserted into a picture placeholder and cropped to fit, as PowerPoint does."

    s = prs.slides.add_slide(L[2])
    s.shapes.title.text = "Section: Outlook"
    if len(s.placeholders) > 1:
        s.placeholders[1].text = "FY2026 priorities and risks"

    s = prs.slides.add_slide(L[3])
    s.shapes.title.text = "Two-content layout"
    phs = [ph for ph in s.placeholders if ph.placeholder_format.idx in (1, 2)]
    if len(phs) == 2:
        phs[0].text_frame.text = "Opportunities"
        for t in ["Central distribution", "Cirrus adjacent markets", "Direct channel"]:
            phs[0].text_frame.add_paragraph().text = t
        phs[1].text_frame.text = "Risks"
        for t in ["Freight volatility", "FX exposure", "Talent retention"]:
            phs[1].text_frame.add_paragraph().text = t

    prs.core_properties.title = "Northwind FY2025"
    prs.core_properties.author = "docrender demo (python-pptx)"
    buf = io.BytesIO(); prs.save(buf)
    return buf.getvalue()


# ----------------------------------------------------------------------------------------------- PDF

def make_pdf(pages: int = 12) -> bytes:
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
    from reportlab.lib.units import cm
    from reportlab.platypus import (Image as RLImage, PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle)

    buf = io.BytesIO()
    styles = getSampleStyleSheet()
    h1 = ParagraphStyle("H1x", parent=styles["Heading1"], textColor=colors.HexColor("#1F4E78"))

    class Doc(SimpleDocTemplate):
        def afterFlowable(self, f):
            if isinstance(f, Paragraph) and f.style.name == "H1x":
                key = f"h{self.seq.nextf('heading')}"
                self.canv.bookmarkPage(key)
                self.canv.addOutlineEntry(f.getPlainText(), key, level=0)

    def footer(canvas, doc):
        canvas.saveState(); canvas.setFont("Helvetica", 8); canvas.setFillColor(colors.grey)
        canvas.drawString(2 * cm, 1.2 * cm, "Northwind · FY2025 report (reportlab)")
        canvas.drawRightString(A4[0] - 2 * cm, 1.2 * cm, f"Page {doc.page}")
        canvas.restoreState()

    d = Doc(buf, pagesize=A4, title="FY2025 report", author="docrender demo (reportlab)", subject="Sample PDF")
    story = [Paragraph("FY2025 Annual Report", styles["Title"]), Spacer(1, 12)]
    for i in range(1, pages + 1):
        story.append(Paragraph(f"Chapter {i}: {RNG.choice(['Markets', 'Operations', 'Finance', 'People', 'Risk'])}", h1))
        for _ in range(2):
            story.append(Paragraph(LOREM + " <b>Bold</b>, <i>italic</i> and <font color='#C00000'>red</font> inline text. "
                                   "<a href='https://example.org' color='blue'>External link</a>.", styles["BodyText"]))
            story.append(Spacer(1, 6))
        if i % 3 == 1:
            data = [["Region", "Revenue", "Growth"]] + [[r, f"${RNG.randint(40, 90)}M", f"{RNG.uniform(-5, 25):.1f}%"] for r in REGIONS]
            t = Table(data, colWidths=[5 * cm, 4 * cm, 3 * cm])
            t.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1F4E78")), ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                                   ("GRID", (0, 0), (-1, -1), 0.5, colors.grey), ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#EEF3F8")]),
                                   ("ALIGN", (1, 1), (-1, -1), "RIGHT")]))
            story += [t, Spacer(1, 10)]
        if i % 3 == 2:
            story += [RLImage(io.BytesIO(chart_png()), width=15 * cm, height=7 * cm), Spacer(1, 8)]
        story.append(PageBreak())
    d.build(story, onFirstPage=footer, onLaterPages=footer)
    return buf.getvalue()


# ----------------------------------------------------------------------------------------------- ODF

def make_odt() -> bytes:
    from odf.opendocument import OpenDocumentText
    from odf.style import ParagraphProperties, Style, TableCellProperties, TableColumnProperties, TextProperties
    from odf.table import Table, TableCell, TableColumn, TableRow
    from odf.text import H, List, ListItem, P, Span

    doc = OpenDocumentText()
    st = doc.styles; au = doc.automaticstyles
    h1 = Style(name="Heading 1", family="paragraph"); h1.addElement(TextProperties(fontsize="20pt", fontweight="bold", color="#1F4E78")); st.addElement(h1)
    h2 = Style(name="Heading 2", family="paragraph"); h2.addElement(TextProperties(fontsize="14pt", fontweight="bold", color="#2E75B6")); st.addElement(h2)
    body = Style(name="Body", family="paragraph"); body.addElement(ParagraphProperties(textalign="justify", marginbottom="0.2cm")); st.addElement(body)
    bold = Style(name="B", family="text"); bold.addElement(TextProperties(fontweight="bold")); au.addElement(bold)
    red = Style(name="Red", family="text"); red.addElement(TextProperties(color="#C00000", fontstyle="italic")); au.addElement(red)
    hl = Style(name="HL", family="text"); hl.addElement(TextProperties(backgroundcolor="#FFFF00")); au.addElement(hl)
    head = Style(name="Head", family="table-cell"); head.addElement(TableCellProperties(backgroundcolor="#1F4E78", border="0.5pt solid #888888", padding="0.1cm")); au.addElement(head)
    cellst = Style(name="Cell", family="table-cell"); cellst.addElement(TableCellProperties(border="0.5pt solid #888888", padding="0.1cm")); au.addElement(cellst)
    white = Style(name="White", family="text"); white.addElement(TextProperties(color="#FFFFFF", fontweight="bold")); au.addElement(white)
    col = Style(name="Col", family="table-column"); col.addElement(TableColumnProperties(columnwidth="4cm")); au.addElement(col)

    doc.text.addElement(H(outlinelevel=1, stylename=h1, text="Operations handbook (odfpy)"))
    p = P(stylename=body, text="This OpenDocument text was produced by odfpy. It contains ")
    p.addElement(Span(stylename=bold, text="bold")); p.addText(", ")
    p.addElement(Span(stylename=red, text="red italic")); p.addText(" and ")
    p.addElement(Span(stylename=hl, text="highlighted")); p.addText(" spans.")
    doc.text.addElement(p)
    doc.text.addElement(H(outlinelevel=2, stylename=h2, text="Checklist"))
    lst = List()
    for t in ["Confirm inventory counts", "Reconcile freight invoices", "Publish weekly dashboard"]:
        li = ListItem(); li.addElement(P(text=t)); lst.addElement(li)
    doc.text.addElement(lst)
    doc.text.addElement(H(outlinelevel=2, stylename=h2, text="Warehouse capacity"))
    tbl = Table(name="Capacity")
    tbl.addElement(TableColumn(numbercolumnsrepeated=4, stylename=col))
    tr = TableRow()
    for h in ["Site", "Pallets", "Utilisation", "Owner"]:
        c = TableCell(stylename=head); pp = P(); pp.addElement(Span(stylename=white, text=h)); c.addElement(pp); tr.addElement(c)
    tbl.addElement(tr)
    for site in ["Leeds", "Lyon", "Łódź", "Porto", "Graz"]:
        tr = TableRow()
        for v in [site, str(RNG.randint(800, 4000)), f"{RNG.randint(50, 98)}%", RNG.choice(["A. Kim", "R. Silva", "J. Novak"])]:
            c = TableCell(stylename=cellst); c.addElement(P(text=v)); tr.addElement(c)
        tbl.addElement(tr)
    doc.text.addElement(tbl)
    for _ in range(4):
        doc.text.addElement(P(stylename=body, text=LOREM))
    buf = io.BytesIO(); doc.write(buf)
    return buf.getvalue()


def make_ods() -> bytes:
    from odf.opendocument import OpenDocumentSpreadsheet
    from odf.table import Table, TableCell, TableRow
    from odf.text import P

    doc = OpenDocumentSpreadsheet()
    t = Table(name="Inventory")
    hdr = TableRow()
    for h in ["SKU", "Item", "Qty", "Unit cost"]:
        c = TableCell(valuetype="string"); c.addElement(P(text=h)); hdr.addElement(c)
    t.addElement(hdr)
    for i in range(200):
        tr = TableRow()
        for v in [f"SKU-{i:04d}", RNG.choice(PRODUCTS) + " part", RNG.randint(0, 900), round(RNG.uniform(0.5, 90), 2)]:
            if isinstance(v, str):
                c = TableCell(valuetype="string"); c.addElement(P(text=v))
            else:
                c = TableCell(valuetype="float", value=v); c.addElement(P(text=str(v)))
            tr.addElement(c)
        t.addElement(tr)
    doc.spreadsheet.addElement(t)
    buf = io.BytesIO(); doc.write(buf)
    return buf.getvalue()


# ----------------------------------------------------------------------------------------- RTF / EPUB

def make_rtf() -> bytes:
    def u(s: str) -> str:
        return "".join(c if ord(c) < 128 else f"\\u{ord(c) if ord(c) < 32768 else ord(c) - 65536}?" for c in s)
    row = lambda cells, shade=None: (
        "\\trowd\\trgaph108" + "".join(f"{'\\clcbpat3' if shade else ''}\\clbrdrt\\brdrs\\clbrdrl\\brdrs\\clbrdrb\\brdrs\\clbrdrr\\brdrs\\cellx{(i + 1) * 2600}" for i in range(len(cells)))
        + "".join(f"\\pard\\intbl {'\\b ' if shade else ''}{u(c)}{'\\b0' if shade else ''}\\cell" for c in cells) + "\\row\n")
    parts = [
        "{\\rtf1\\ansi\\ansicpg1252\\deff0{\\fonttbl{\\f0\\froman Times New Roman;}{\\f1\\fswiss Arial;}{\\f2\\fmodern Courier New;}}",
        "{\\colortbl;\\red31\\green78\\blue120;\\red192\\green0\\blue0;\\red221\\green235\\blue247;}",
        "{\\info{\\title Field report}{\\author docrender demo}}\\paperw11906\\paperh16838\\margl1440\\margr1440\n",
        "\\pard\\qc\\f1\\fs40\\cf1\\b Field report\\b0\\cf0\\par\n",
        "\\pard\\qc\\fs20\\i Generated as hand-written RTF\\i0\\par\\par\n",
        f"\\pard\\qj\\f0\\fs24\\fi360 {u(LOREM)} Unicode: {u('café, naïve, Zürich, Ελληνικά, 日本語, ✓')}.\\par\n",
        "\\pard\\f0\\fs24 Styles: {\\b bold} {\\i italic} {\\ul underline} {\\strike strike} {\\cf2 red} {\\highlight3 highlight} H{\\sub 2}O x{\\super 2} {\\f2 monospace}\\par\\par\n",
        "\\pard\\li720\\fi-360 \\bullet\\tab First bullet\\par\\bullet\\tab Second bullet\\par\\pard\\par\n",
        row(["Site", "Visits", "Issues"], shade=True),
        row(["Leeds", "14", "2"]), row(["Lyon", "9", "0"]), row(["Porto", "21", "5"]),
        "\\pard\\par{\\field{\\*\\fldinst HYPERLINK \"https://example.org\"}{\\fldrslt {\\ul\\cf1 example.org link}}}\\par\n",
        "\\page\\pard\\f1\\fs32\\cf1\\b Page two\\b0\\cf0\\par\\f0\\fs24 Content after an explicit page break.\\par}",
    ]
    return "".join(parts).encode("cp1252")


def make_epub() -> bytes:
    buf = io.BytesIO()
    z = zipfile.ZipFile(buf, "w")
    z.writestr(zipfile.ZipInfo("mimetype"), "application/epub+zip", compress_type=zipfile.ZIP_STORED)
    z.writestr("META-INF/container.xml", '<?xml version="1.0"?><container version="1.0" xmlns="urn:oasis:names:tc:opendocument:xmlns:container"><rootfiles><rootfile full-path="OEBPS/content.opf" media-type="application/oebps-package+xml"/></rootfiles></container>')
    chapters = [("The Harbour", "c1"), ("Northern Lights", "c2"), ("The Long Road", "c3")]
    css = "body{font-family:Georgia,serif;line-height:1.6;margin:1.5em}h1{color:#7a2e0e;border-bottom:2px solid #e5c9a8;padding-bottom:.2em}p:first-of-type::first-letter{font-size:3em;float:left;line-height:1;margin-right:.08em;color:#7a2e0e}.note{background:#f6efe4;border-left:4px solid #c08a4a;padding:.5em 1em}"
    z.writestr("OEBPS/style.css", css)
    z.writestr("OEBPS/cover.jpg", photo_jpeg(600, 380))
    manifest = ['<item id="css" href="style.css" media-type="text/css"/>', '<item id="cover" href="cover.jpg" media-type="image/jpeg" properties="cover-image"/>',
                '<item id="nav" href="nav.xhtml" media-type="application/xhtml+xml" properties="nav"/>']
    spine = []
    for i, (title, cid) in enumerate(chapters):
        img = '<p><img src="cover.jpg" alt="Harbour at dusk" style="width:100%"/></p>' if i == 0 else ""
        body = "".join(f"<p>{LOREM}</p>" for _ in range(6))
        nxt = f'<p><a href="{chapters[i + 1][1]}.xhtml">Continue to “{chapters[i + 1][0]}” →</a></p>' if i + 1 < len(chapters) else ""
        z.writestr(f"OEBPS/{cid}.xhtml", f'<?xml version="1.0" encoding="utf-8"?><html xmlns="http://www.w3.org/1999/xhtml"><head><title>{title}</title><link rel="stylesheet" href="style.css"/></head><body><h1>Chapter {i + 1}: {title}</h1>{img}{body}<div class="note">An aside rendered with the publisher stylesheet.</div>{nxt}</body></html>')
        manifest.append(f'<item id="{cid}" href="{cid}.xhtml" media-type="application/xhtml+xml"/>'); spine.append(f'<itemref idref="{cid}"/>')
    z.writestr("OEBPS/nav.xhtml", '<?xml version="1.0" encoding="utf-8"?><html xmlns="http://www.w3.org/1999/xhtml" xmlns:epub="http://www.idpf.org/2007/ops"><head><title>Contents</title></head><body><nav epub:type="toc"><ol>' + "".join(f'<li><a href="{c}.xhtml">{t}</a></li>' for t, c in chapters) + "</ol></nav></body></html>")
    z.writestr("OEBPS/content.opf", f'<?xml version="1.0" encoding="utf-8"?><package xmlns="http://www.idpf.org/2007/opf" version="3.0" unique-identifier="uid"><metadata xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:identifier id="uid">urn:uuid:docrender-demo-1</dc:identifier><dc:title>Coastal Stories</dc:title><dc:creator>docrender demo</dc:creator><dc:language>en</dc:language><meta property="dcterms:modified">2026-01-01T00:00:00Z</meta></metadata><manifest>{"".join(manifest)}</manifest><spine>{"".join(spine)}</spine></package>')
    z.close()
    return buf.getvalue()


# ------------------------------------------------------------------------------------ text and data

def make_text_set(scale: int) -> dict[str, bytes]:
    rows = list(sales_rows(max(200, scale)))
    out: dict[str, bytes] = {}
    s = io.StringIO(); w = csv.DictWriter(s, fieldnames=list(rows[0].keys())); w.writeheader(); w.writerows(rows)
    out["orders.csv"] = s.getvalue().encode()
    out["orders.json"] = json.dumps({"generated": "2026-02-14", "count": len(rows), "orders": rows}, default=str, indent=2).encode()
    out["config.yaml"] = (
        "# Service configuration\nservice:\n  name: northwind-api\n  replicas: 3\n  ports: [8080, 8443]\n"
        "defaults: &defaults\n  timeout: 30s\n  retries: 3\nregions:\n" + "".join(f"  - name: {r}\n    <<: *defaults\n    weight: {RNG.randint(1, 9)}\n" for r in REGIONS)
        + "---\n# second document\nfeature_flags:\n  cirrus_launch: true\n  legacy_atlas: false\n").encode()
    out["catalog.xml"] = ('<?xml version="1.0" encoding="UTF-8"?>\n<!-- Product catalogue -->\n<catalog xmlns:p="urn:example:product" updated="2026-02-14">\n'
                          + "".join(f'  <p:product sku="SKU-{i:03d}" family="{RNG.choice(PRODUCTS)}">\n    <name>Item {i}</name>\n    <price currency="USD">{RNG.uniform(5, 500):.2f}</price>\n    <description><![CDATA[Contains <markup> & symbols]]></description>\n  </p:product>\n' for i in range(40))
                          + "</catalog>\n").encode()
    out["README.md"] = (
        "---\ntitle: Release notes\nversion: 2.4.0\n---\n# Release notes 2.4.0\n\n> Highlights of this release.\n\n## Features\n\n- [x] Streaming exports\n- [x] **Bold** and *italic* and ~~strike~~\n- [ ] Offline mode\n\n"
        "## Compatibility\n\n| Platform | Status | Notes |\n|---|:---:|---|\n| Windows | ✅ | 10 and 11 |\n| macOS | ✅ | 13+ |\n| Linux | ⚠️ | glibc 2.31+ |\n\n"
        "## Code\n\n```ts\nimport { renderDocument } from 'docrender';\nawait renderDocument(el, file);\n```\n\n"
        "Raw HTML is sanitised: <span style=\"color:red\">red</span> <img src=x onerror=alert(1)>\n\nAutolink: https://example.org\n").encode()
    out["server.log"] = "\n".join(
        f"2026-02-14T{(i // 3600) % 24:02d}:{(i // 60) % 60:02d}:{i % 60:02d}Z {RNG.choice(['INFO ', 'INFO ', 'WARN ', 'ERROR', 'DEBUG'])} [{RNG.choice(['api', 'db', 'auth', 'queue'])}] request id={RNG.randint(10**7, 10**8)} took={RNG.randint(1, 900)}ms"
        for i in range(max(2000, scale * 10))).encode()
    out["page.html"] = ("<!doctype html><html><head><title>Status page</title><style>body{font-family:system-ui;margin:2em;background:#f7f9fc}"
                        ".card{background:#fff;border-radius:10px;padding:1em 1.5em;box-shadow:0 2px 8px #0002;margin:1em 0}.ok{color:#1b7f3b}.bad{color:#b00020}</style>"
                        "<script>document.body.innerHTML='SCRIPT RAN (should never happen)'</script></head><body><h1>System status</h1>"
                        + "".join(f"<div class='card'><h3>{s}</h3><p class='{c}'>{t}</p></div>" for s, c, t in [("API", "ok", "Operational"), ("Database", "ok", "Operational"), ("Queue", "bad", "Degraded performance")])
                        + "<button onclick=\"alert('x')\">Inline handler (inert)</button></body></html>").encode()
    out["notes.txt"] = ("Meeting notes – 14 Feb 2026\n\nAttendees:\tA. Kim, R. Silva, J. Novak\n\n" + "\n".join(f"{i}. {LOREM[:90]}" for i in range(1, 30)) + "\n\nUnicode check: café · Zürich · Ελληνικά · 日本語 · emoji 📄\n").encode("utf-8")
    return out


# ------------------------------------------------------------------------------------------- driver

def generate_all(out_dir: Path, scale: int = 5000, pdf_pages: int = 12) -> list[Sample]:
    out_dir.mkdir(parents=True, exist_ok=True)
    meta: list[Sample] = []

    def put(name: str, data: bytes, group: str, title: str, producer: str, exercises: str):
        (out_dir / name).write_bytes(data)
        meta.append(Sample(name, group, title, producer, exercises, len(data)))

    gens = [
        ("annual-review.docx", make_docx, "Office", "Annual review (Word)", "python-docx",
         "Default Word template styles, headings, bullet + numbered lists, table style with shading and merged cells, PNG picture, header/footer with PAGE/NUMPAGES fields, hyperlink, landscape section"),
        ("fy2025-workbook.xlsx", lambda: make_xlsx(scale), "Office", f"FY2025 workbook (Excel, {scale:,} rows)", "openpyxl",
         "Merged title, accounting/percent/date/scaled formats, colour scale, data bars, cellIs rule, frozen panes, comments, hyperlink, rotated text, bar/pie/line charts WITHOUT cached values, image, hidden column and sheet, number-format torture sheet"),
        ("board-deck.pptx", make_pptx, "Office", "Board deck (PowerPoint)", "python-pptx",
         "Microsoft default template masters/layouts, title/bullets/section/two-content/picture layouts, column/doughnut/line/scatter charts, table with fills, 16 preset shapes, gradients, connectors, rotation, rich text, speaker notes, picture placeholder crop"),
        ("fy2025-report.pdf", lambda: make_pdf(pdf_pages), "Documents", f"Annual report (PDF, {pdf_pages + 1}+ pages)", "reportlab",
         "Multi-page flowables, bookmarks/outline, tables, embedded image, links, running footer"),
        ("handbook.odt", make_odt, "OpenDocument", "Operations handbook (ODT)", "odfpy", "Named + automatic styles, spans, list, table with cell styles, non-Latin text"),
        ("inventory.ods", make_ods, "OpenDocument", "Inventory (ODS)", "odfpy", "Typed float/string cells, 200 rows"),
        ("field-report.rtf", make_rtf, "Documents", "Field report (RTF)", "hand-written", "Font/colour tables, \\u Unicode, character styles, bullets, bordered shaded table, HYPERLINK field, page break"),
        ("coastal-stories.epub", make_epub, "Documents", "Coastal Stories (EPUB 3)", "hand-written zip", "OPF spine, nav TOC, publisher CSS with drop caps, JPEG, cross-chapter links"),
    ]
    for name, fn, group, title, producer, ex in gens:
        try:
            put(name, fn(), group, title, producer, ex)
        except Exception as e:  # keep going; report in the UI
            meta.append(Sample(name, group, f"{title} — generator failed: {e}", producer, ex, 0))
    labels = {"orders.csv": "Orders (CSV)", "orders.json": "Orders (JSON)", "config.yaml": "Service config (YAML, multi-doc, anchors)",
              "catalog.xml": "Product catalogue (XML, namespaces, CDATA)", "README.md": "Release notes (Markdown, GFM, front matter, unsafe HTML)",
              "server.log": "Server log", "page.html": "Status page (HTML with a script that must NOT run)", "notes.txt": "Meeting notes (UTF-8 text)"}
    for name, data in make_text_set(scale).items():
        put(name, data, "Text & data", labels[name], "python stdlib", "")
    (out_dir / "_index.json").write_text(json.dumps([asdict(m) for m in meta], indent=2))
    return meta


if __name__ == "__main__":
    import sys
    target = Path(sys.argv[1]) if len(sys.argv) > 1 else Path(__file__).parent / "static" / "samples"
    for m in generate_all(target):
        print(f"{m.size:>10,}  {m.file:28} {m.title}")
