"""Ground truth for the LLM-extraction benchmark.

Reads the fixtures with independent libraries (openpyxl, python-pptx, pypdf) and writes the facts
an LLM must be able to see in an extraction: values as Excel/PowerPoint DISPLAY them, chart data,
slide titles, table rows. Each fact is a list of tokens that must all appear on one line of the
extracted text (so a table row whose cells got scattered across lines does not count).

Usage: python bench/truth.py  ->  bench/truth.json
"""
import datetime as dt
import json
import pathlib
import re

import openpyxl
from pptx import Presentation
from pypdf import PdfReader

ROOT = pathlib.Path(__file__).resolve().parent.parent
FX = ROOT / "fixtures" / "py"


def pct(v, d=1):
    return f"{v * 100:.{d}f}%"


def xlsx_facts():
    wb = openpyxl.load_workbook(FX / "fy2025-workbook.xlsx")
    facts = []
    s = wb["Summary"]
    b2 = s["B2"].value  # format: dddd, mmmm d, yyyy h:mm AM/PM
    facts.append({"id": "xlsx.date-long", "desc": "Summary!B2 long date format",
                  "tokens": [b2.strftime("%A, %B ") + str(b2.day) + b2.strftime(", %Y ") + f"{b2.hour % 12 or 12}:{b2.minute:02d} " + ("AM" if b2.hour < 12 else "PM")]})
    for r in range(5, 10):
        region = s.cell(r, 1).value
        total = s.cell(r, 6).value      # $#,##0,,"M"
        growth = s.cell(r, 7).value     # 0.0%;[Red]-0.0%
        share = s.cell(r, 8).value      # 0.0%
        q1 = s.cell(r, 2).value         # accounting, thousands separators
        facts.append({"id": f"xlsx.summary-row-{region}", "desc": f"Summary row {region}: Q1, Total ($M), Growth %, Share %",
                      "tokens": [region, f"{q1:,}", f"${round(total / 1_000_000):,}M", pct(growth), pct(share)]})
    o = wb["Orders"]
    d, price, rev, margin = o.cell(2, 2).value, o.cell(2, 6).value, o.cell(2, 7).value, o.cell(2, 8).value
    facts.append({"id": "xlsx.orders-first-row", "desc": "Orders row 2: ISO date, price, $ revenue, margin %",
                  "tokens": [str(o.cell(2, 1).value), d.strftime("%Y-%m-%d"), f"{price:,.2f}", f"${rev:,.2f}", pct(margin, 2)]})
    t = wb["Trend"]
    m = t.cell(2, 1).value
    facts.append({"id": "xlsx.trend-month", "desc": "Trend row 2: 'mmm yy' month with its three series values",
                  "tokens": [m.strftime("%b %y"), str(t.cell(2, 2).value), str(t.cell(2, 3).value), str(t.cell(2, 4).value)]})
    # Formats sheet: number-format torture test. Expected = what Excel displays.
    expected = {
        "0.00": "3.14", "#,##0": "1,234,567", "0.00E+00": "1.23E-04", "# ?/?": "3/4", "0%": "26%",
        "$#,##0.00_);($#,##0.00)": "($1,234.50)", "yyyy-mm-dd hh:mm:ss": "2025-07-04 13:05:09",
        "[h]:mm": "42:00", "mmm d, yyyy": "Mar 1, 1900", '@" units"': "128 units", "000-00-0000": "123-45-6789",
        '[>=1000000]0.0,,"M";[>=1000]0.0,"K";0': "2.5M",
    }
    f = wb["Formats"]
    seen_zero = False
    for r in range(2, f.max_row + 1):
        code = f.cell(r, 1).value
        if code == '[Blue]#,##0;[Red]-#,##0;"zero"':
            exp = "zero" if seen_zero else "-42"
            seen_zero = True
        else:
            exp = expected.get(code)
        if exp:
            facts.append({"id": f"xlsx.format-{r}", "desc": f"Formats!C{r} displays {exp!r} (code {code})", "tokens": [exp]})
    facts.append({"id": "xlsx.chart-bar-title", "desc": "Bar chart exists (title)", "tokens": ["Quarterly revenue by region"]})
    facts.append({"id": "xlsx.chart-line-title", "desc": "Line chart exists (title)", "tokens": ["Units per month"]})
    return facts


def pptx_facts():
    prs = Presentation(FX / "board-deck.pptx")
    facts = []
    for i, slide in enumerate(prs.slides, 1):
        title = slide.shapes.title.text if slide.shapes.title is not None and slide.shapes.title.has_text_frame else None
        if not title:  # slide 6 uses a text box as its title
            boxes = [sh for sh in slide.shapes if sh.has_text_frame and sh.text_frame.text.strip()]
            title = boxes[0].text_frame.text if boxes else None
        if title:
            facts.append({"id": f"pptx.title-{i}", "desc": f"Slide {i} title", "tokens": [title]})
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame.text.strip():
            facts.append({"id": f"pptx.notes-{i}", "desc": f"Slide {i} speaker notes", "tokens": [slide.notes_slide.notes_text_frame.text.split(".")[0]]})
        for sh in slide.shapes:
            if sh.has_chart:
                ch = sh.chart
                if ch.chart_type is not None and "XY" in str(ch.chart_type):
                    continue  # scatter: 40 random points, not a useful line-level fact
                for plot in ch.plots:
                    cats = [str(c) for c in plot.categories]
                    for ser in plot.series:
                        vals = [f"{v:g}" for v in ser.values]
                        # kind=series: passes as one row (name + values) OR as a column of a table whose
                        # rows are categories; numbers compare by value (26 == 26.0).
                        facts.append({"id": f"pptx.chart-{i}-{ser.name}", "desc": f"Slide {i} chart series {ser.name} values",
                                      "tokens": [ser.name, *vals], "kind": "series", "series": ser.name,
                                      "categories": cats, "values": list(ser.values)})
            if sh.has_table:
                for r_i, row in enumerate(sh.table.rows):
                    if r_i == 0:
                        continue
                    cells = [c.text for c in row.cells]
                    facts.append({"id": f"pptx.table-{i}-{cells[0]}", "desc": f"Slide {i} table row {cells[0]}", "tokens": cells})
    for t in ["Central distribution", "Freight volatility", "Freight renegotiation"]:
        facts.append({"id": f"pptx.text-{t}", "desc": f"Body text '{t}'", "tokens": [t]})
    return facts


def pdf_facts():
    reader = PdfReader(FX / "fy2025-report.pdf")
    facts = [{"id": "pdf.title", "desc": "Document title", "tokens": ["FY2025 Annual Report"]}]
    regions = {"North", "South", "East", "West", "Central"}
    for p_i, page in enumerate(reader.pages, 1):
        lines = [l.strip() for l in page.extract_text().splitlines()]
        for line in lines:
            h = re.match(r"^(Chapter \d+: \w+)$", line)
            if h:
                facts.append({"id": f"pdf.heading-{h.group(1)}", "desc": f"Page {p_i} heading", "tokens": [h.group(1)]})
        # pypdf emits table cells one per line, in reading order: Region, Revenue, Growth, then triples.
        for i in range(len(lines) - 2):
            if lines[i] in regions and re.fullmatch(r"\$\d+M", lines[i + 1]) and re.fullmatch(r"-?\d+\.\d%", lines[i + 2]):
                facts.append({"id": f"pdf.table-p{p_i}-{lines[i]}", "desc": f"Page {p_i} table row {lines[i]}", "tokens": lines[i:i + 3]})
    return facts, len(reader.pages)


if __name__ == "__main__":
    pdf, pages = pdf_facts()
    out = {
        "fy2025-workbook.xlsx": xlsx_facts(),
        "board-deck.pptx": pptx_facts(),
        "fy2025-report.pdf": pdf,
        "_meta": {"pdfPages": pages, "generated": dt.date.today().isoformat()},
    }
    (ROOT / "bench" / "truth.json").write_text(json.dumps(out, indent=2, ensure_ascii=False), encoding="utf-8")
    for k, v in out.items():
        if not k.startswith("_"):
            print(f"{k}: {len(v)} facts")
