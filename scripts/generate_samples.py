"""
Generate controlled sample documents for testing the Office preview POC.

Produces real OOXML files with python-docx / python-pptx / openpyxl (no mocks):
  samples/generated/  - formatting, large and security-injection documents
  samples/invalid/    - corrupted, mismatched, unsupported and zip-bomb inputs

Usage:  python scripts/generate_samples.py
"""

from __future__ import annotations

import datetime as dt
import io
import os
import random
import zipfile
from pathlib import Path

from PIL import Image, ImageDraw

ROOT = Path(__file__).resolve().parent.parent
GEN = ROOT / "samples" / "generated"
BAD = ROOT / "samples" / "invalid"
GEN.mkdir(parents=True, exist_ok=True)
BAD.mkdir(parents=True, exist_ok=True)
random.seed(42)


# --------------------------------------------------------------------------- images
def make_image(w: int, h: int, label: str, fmt: str = "PNG", hue: int = 0) -> io.BytesIO:
    img = Image.new("RGB", (w, h))
    px = img.load()
    for y in range(h):
        for x in range(w):
            px[x, y] = ((x * 255 // w + hue) % 256, (y * 255 // h) % 256, (160 + hue) % 256)
    d = ImageDraw.Draw(img)
    d.rectangle([10, 10, w - 10, h - 10], outline=(255, 255, 255), width=4)
    d.ellipse([w // 4, h // 4, w * 3 // 4, h * 3 // 4], outline=(255, 255, 0), width=6)
    d.text((20, 20), label, fill=(255, 255, 255))
    buf = io.BytesIO()
    img.save(buf, fmt, quality=85) if fmt == "JPEG" else img.save(buf, fmt)
    buf.seek(0)
    return buf


LOREM = (
    "Lorem ipsum dolor sit amet, consectetur adipiscing elit. Integer nec odio. Praesent libero. "
    "Sed cursus ante dapibus diam. Sed nisi. Nulla quis sem at nibh elementum imperdiet. Duis "
    "sagittis ipsum. Praesent mauris. Fusce nec tellus sed augue semper porta. Mauris massa."
)


# --------------------------------------------------------------------------- DOCX
def docx_shade(cell, hex_fill: str) -> None:
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_fill)
    tc_pr.append(shd)


def docx_hyperlink(paragraph, url: str, text: str) -> None:
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.opc.constants import RELATIONSHIP_TYPE as RT

    r_id = paragraph.part.relate_to(url, RT.HYPERLINK, is_external=True)
    link = OxmlElement("w:hyperlink")
    link.set(qn("r:id"), r_id)
    run = OxmlElement("w:r")
    rpr = OxmlElement("w:rPr")
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rpr.append(color)
    rpr.append(u)
    run.append(rpr)
    t = OxmlElement("w:t")
    t.text = text
    run.append(t)
    link.append(run)
    paragraph._p.append(link)


def build_docx_formatting() -> None:
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_COLOR_INDEX
    from docx.shared import Pt, RGBColor, Inches

    doc = Document()
    sec = doc.sections[0]
    sec.header.paragraphs[0].text = "Contoso Ltd. - Quarterly Report (header)"
    sec.footer.paragraphs[0].text = "Confidential - generated test document (footer)"

    doc.add_heading("Quarterly Business Review", 0)
    p = doc.add_paragraph("This document exercises ")
    p.add_run("bold").bold = True
    p.add_run(", ")
    p.add_run("italic").italic = True
    p.add_run(", ")
    p.add_run("underlined").underline = True
    p.add_run(", ")
    r = p.add_run("coloured")
    r.font.color.rgb = RGBColor(0xC0, 0x39, 0x2B)
    p.add_run(", ")
    r = p.add_run("highlighted")
    r.font.highlight_color = WD_COLOR_INDEX.YELLOW
    p.add_run(" and ")
    r = p.add_run("large serif")
    r.font.size = Pt(18)
    r.font.name = "Georgia"
    p.add_run(" text runs.")

    doc.add_heading("1. Executive summary", 1)
    doc.add_paragraph(LOREM)
    c = doc.add_paragraph("Centered paragraph with justified neighbours.")
    c.alignment = WD_ALIGN_PARAGRAPH.CENTER
    j = doc.add_paragraph(LOREM * 2)
    j.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    doc.add_heading("1.1 Key points", 2)
    for t in ["Revenue grew 14% year over year", "Operating margin improved", "Two new regions launched"]:
        doc.add_paragraph(t, style="List Bullet")
    doc.add_heading("1.2 Next steps", 2)
    for t in ["Finalize budget", "Hire regional leads", "Ship v2 platform"]:
        doc.add_paragraph(t, style="List Number")

    doc.add_heading("2. Regional performance (table)", 1)
    table = doc.add_table(rows=6, cols=4)
    table.style = "Table Grid"
    hdr = ["Region", "Q1", "Q2", "Change"]
    for i, h in enumerate(hdr):
        cell = table.rows[0].cells[i]
        cell.text = h
        cell.paragraphs[0].runs[0].bold = True
        docx_shade(cell, "1F4E79")
        cell.paragraphs[0].runs[0].font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    data = [("North", 120, 138), ("South", 98, 91), ("East", 143, 160), ("West", 77, 102)]
    for ri, (reg, a, b) in enumerate(data, start=1):
        row = table.rows[ri].cells
        row[0].text, row[1].text, row[2].text = reg, f"${a}k", f"${b}k"
        row[3].text = f"{(b - a) / a:+.1%}"
        if ri % 2 == 0:
            for cell in row:
                docx_shade(cell, "DDEBF7")
    merged = table.rows[5].cells[0].merge(table.rows[5].cells[2])
    merged.text = "Merged cell spanning three columns (total)"
    table.rows[5].cells[3].text = "+11.9%"

    doc.add_heading("3. Embedded image", 1)
    doc.add_picture(make_image(640, 360, "PNG image in DOCX"), width=Inches(5))
    doc.add_paragraph("Figure 1 - a generated PNG gradient.").italic = True

    doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
    doc.add_heading("4. Second page (explicit page break)", 1)
    p = doc.add_paragraph("A safe external link: ")
    docx_hyperlink(p, "https://example.com/report", "example.com/report")
    for _ in range(6):
        doc.add_paragraph(LOREM)
    doc.add_picture(make_image(400, 300, "JPEG image", "JPEG", hue=90), width=Inches(3))
    doc.save(GEN / "docx-formatting.docx")


def build_docx_large(pages_hint: int = 300) -> None:
    from docx import Document
    from docx.shared import Inches

    doc = Document()
    doc.sections[0].header.paragraphs[0].text = "Large document stress test"
    imgs = [make_image(900, 500, f"Figure {i}", "JPEG", hue=i * 13).getvalue() for i in range(30)]
    for ch in range(1, pages_hint // 5 + 1):
        doc.add_heading(f"Chapter {ch}", 1)
        for s in range(1, 4):
            doc.add_heading(f"Section {ch}.{s}", 2)
            for _ in range(5):
                doc.add_paragraph(LOREM)
        if ch % 2 == 0:
            t = doc.add_table(rows=8, cols=5)
            t.style = "Table Grid"
            for r in range(8):
                for c in range(5):
                    t.cell(r, c).text = f"R{r}C{c}" if r else f"Col {c}"
        doc.add_picture(io.BytesIO(imgs[ch % len(imgs)]), width=Inches(4))
    doc.save(GEN / "docx-large.docx")


def build_docx_security() -> None:
    from docx import Document

    doc = Document()
    doc.add_heading("Security test: HTML / script injection", 1)
    doc.add_paragraph("<script>window.__pwned = true; alert('xss-script')</script>")
    doc.add_paragraph('<img src=x onerror="window.__pwned=true; alert(\'xss-img\')">')
    doc.add_paragraph("\"><svg onload=alert('xss-svg')>")
    p = doc.add_paragraph("javascript: link -> ")
    docx_hyperlink(p, "javascript:window.__pwned=true;alert('xss-link')", "click me (javascript:)")
    p = doc.add_paragraph("data: link -> ")
    docx_hyperlink(p, "data:text/html,<script>alert(1)</script>", "click me (data:)")
    doc.save(GEN / "security-injection.docx")


def build_docx_altchunk() -> None:
    """A .docx with an altChunk (embedded HTML). docx-preview renders these into a same-origin
    iframe by default, which would execute the script. The viewer must disable that."""
    src = zipfile.ZipFile(GEN / "security-injection.docx")
    html = b"<html><body><p>altChunk HTML content</p><script>parent.__pwned = true; parent.alert('altchunk-xss')</script></body></html>"
    with zipfile.ZipFile(GEN / "security-altchunk.docx", "w", zipfile.ZIP_DEFLATED) as z:
        for item in src.infolist():
            data = src.read(item.filename)
            if item.filename == "[Content_Types].xml":
                data = data.replace(b"</Types>", b'<Default Extension="html" ContentType="text/html"/></Types>')
            elif item.filename == "word/_rels/document.xml.rels":
                data = data.replace(b"</Relationships>", b'<Relationship Id="rIdAlt1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/aFChunk" Target="afchunk.html"/></Relationships>')
            elif item.filename == "word/document.xml":
                data = data.replace(b"<w:sectPr", b'<w:altChunk r:id="rIdAlt1"/><w:sectPr', 1)
            z.writestr(item, data)
        z.writestr("word/afchunk.html", html)


# --------------------------------------------------------------------------- PPTX
def pptx_add_chart(slide, kind: str, x, y, w, h, title: str):
    from pptx.chart.data import CategoryChartData
    from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION

    data = CategoryChartData()
    data.categories = ["Q1", "Q2", "Q3", "Q4"]
    types = {
        "bar": XL_CHART_TYPE.COLUMN_CLUSTERED,
        "line": XL_CHART_TYPE.LINE_MARKERS,
        "pie": XL_CHART_TYPE.PIE,
    }
    if kind == "pie":
        data.add_series("Share", (35, 25, 22, 18))
    else:
        data.add_series("2025", (12.5, 15.1, 13.8, 18.2))
        data.add_series("2026", (14.0, 16.4, 17.9, 21.3))
    gf = slide.shapes.add_chart(types[kind], x, y, w, h, data)
    ch = gf.chart
    ch.has_title = True
    ch.chart_title.text_frame.text = title
    ch.has_legend = True
    ch.legend.position = XL_LEGEND_POSITION.BOTTOM
    ch.legend.include_in_layout = False


def build_pptx_mixed() -> None:
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.util import Inches, Pt

    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)  # 16:9

    s = prs.slides.add_slide(prs.slide_layouts[0])
    s.shapes.title.text = "Product Strategy 2027"
    s.placeholders[1].text = "Generated test deck: text, shapes, images, tables, charts"

    s = prs.slides.add_slide(prs.slide_layouts[1])
    s.shapes.title.text = "Agenda (bulleted text)"
    tf = s.placeholders[1].text_frame
    tf.text = "Market overview"
    for lvl, t in [(1, "Segments and trends"), (1, "Competitive landscape"), (0, "Roadmap"), (0, "Financials"), (1, "Budget & hiring")]:
        para = tf.add_paragraph()
        para.text, para.level = t, lvl

    s = prs.slides.add_slide(prs.slide_layouts[5])
    s.shapes.title.text = "Shapes and formatting"
    specs = [
        (MSO_SHAPE.ROUNDED_RECTANGLE, "Discover", "2E86C1"),
        (MSO_SHAPE.CHEVRON, "Design", "28B463"),
        (MSO_SHAPE.CHEVRON, "Build", "F39C12"),
        (MSO_SHAPE.OVAL, "Launch", "C0392B"),
    ]
    for i, (shp, label, color) in enumerate(specs):
        sh = s.shapes.add_shape(shp, Inches(0.8 + i * 3.1), Inches(2.4), Inches(2.8), Inches(1.6))
        sh.fill.solid()
        sh.fill.fore_color.rgb = RGBColor.from_string(color)
        sh.text_frame.text = label
        run = sh.text_frame.paragraphs[0].runs[0]
        run.font.size, run.font.bold = Pt(24), True
        run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    tb = s.shapes.add_textbox(Inches(0.8), Inches(4.8), Inches(11.5), Inches(1.5))
    p = tb.text_frame.paragraphs[0]
    for text, bold, italic, col in [("Bold ", True, False, "000000"), ("italic ", False, True, "1F618D"), ("coloured text run", False, False, "C0392B")]:
        r = p.add_run()
        r.text = text
        r.font.bold, r.font.italic, r.font.size = bold, italic, Pt(28)
        r.font.color.rgb = RGBColor.from_string(col)

    s = prs.slides.add_slide(prs.slide_layouts[5])
    s.shapes.title.text = "Images (PNG + JPEG)"
    s.shapes.add_picture(make_image(800, 450, "PNG in PPTX"), Inches(0.6), Inches(1.8), width=Inches(6))
    s.shapes.add_picture(make_image(600, 450, "JPEG in PPTX", "JPEG", 120), Inches(7), Inches(1.8), width=Inches(5.5))

    s = prs.slides.add_slide(prs.slide_layouts[5])
    s.shapes.title.text = "Table"
    rows, cols = 6, 4
    tbl = s.shapes.add_table(rows, cols, Inches(1), Inches(1.8), Inches(11), Inches(4)).table
    hdr = ["Region", "Revenue", "Margin", "Status"]
    for c, h in enumerate(hdr):
        tbl.cell(0, c).text = h
    for r in range(1, rows):
        vals = [f"Region {r}", f"${random.randint(50, 300)}k", f"{random.randint(5, 40)}%", random.choice(["On track", "At risk", "Ahead"])]
        for c, v in enumerate(vals):
            tbl.cell(r, c).text = v

    s = prs.slides.add_slide(prs.slide_layouts[5])
    s.shapes.title.text = "Bar and line charts"
    pptx_add_chart(s, "bar", Inches(0.5), Inches(1.6), Inches(6.1), Inches(5.4), "Revenue by quarter ($M)")
    pptx_add_chart(s, "line", Inches(6.8), Inches(1.6), Inches(6.1), Inches(5.4), "Growth trend")

    s = prs.slides.add_slide(prs.slide_layouts[5])
    s.shapes.title.text = "Pie chart"
    pptx_add_chart(s, "pie", Inches(3), Inches(1.6), Inches(7), Inches(5.6), "Market share")

    s = prs.slides.add_slide(prs.slide_layouts[0])
    s.shapes.title.text = "Thank you"
    s.placeholders[1].text = "Questions?"
    prs.save(GEN / "pptx-mixed-content.pptx")


def build_pptx_large(n: int = 150) -> None:
    from pptx import Presentation
    from pptx.util import Inches

    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    imgs = [make_image(800, 450, f"Image {i}", "JPEG", i * 30).getvalue() for i in range(8)]
    for i in range(1, n + 1):
        if i % 5 == 0:
            s = prs.slides.add_slide(prs.slide_layouts[5])
            s.shapes.title.text = f"Slide {i}: chart"
            pptx_add_chart(s, "bar" if i % 10 else "line", Inches(1), Inches(1.6), Inches(11), Inches(5.4), f"Metric {i}")
        elif i % 3 == 0:
            s = prs.slides.add_slide(prs.slide_layouts[5])
            s.shapes.title.text = f"Slide {i}: image"
            s.shapes.add_picture(io.BytesIO(imgs[i % 8]), Inches(2.5), Inches(1.6), width=Inches(8))
        else:
            s = prs.slides.add_slide(prs.slide_layouts[1])
            s.shapes.title.text = f"Slide {i}: talking points"
            tf = s.placeholders[1].text_frame
            tf.text = f"Point A for slide {i}"
            for k in "BCD":
                tf.add_paragraph().text = f"Point {k}: {LOREM[:80]}"
    prs.save(GEN / "pptx-large.pptx")


def build_pptx_security() -> None:
    from pptx import Presentation
    from pptx.util import Inches

    prs = Presentation()
    s = prs.slides.add_slide(prs.slide_layouts[1])
    s.shapes.title.text = "<img src=x onerror=\"window.__pwned=true;alert('pptx')\">"
    tf = s.placeholders[1].text_frame
    tf.text = "<script>window.__pwned=true;alert('pptx-script')</script>"
    p = tf.add_paragraph()
    r = p.add_run()
    r.text = "javascript: hyperlink"
    r.hyperlink.address = "javascript:window.__pwned=true;alert('pptx-link')"
    tb = s.shapes.add_textbox(Inches(1), Inches(6), Inches(6), Inches(1))
    tb.text_frame.text = "\"><svg onload=alert(1)>"
    prs.save(GEN / "security-injection.pptx")


# --------------------------------------------------------------------------- XLSX
def build_xlsx_formatted() -> None:
    from openpyxl import Workbook
    from openpyxl.chart import BarChart, LineChart, Reference
    from openpyxl.drawing.image import Image as XLImage
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    wb = Workbook()
    thin = Side(style="thin", color="7F7F7F")
    thick = Side(style="medium", color="1F4E79")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws = wb.active
    ws.title = "Summary"
    ws.merge_cells("A1:F1")
    ws["A1"] = "FY2026 Regional Summary"
    ws["A1"].font = Font(size=16, bold=True, color="FFFFFF")
    ws["A1"].fill = PatternFill("solid", fgColor="1F4E79")
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 30
    headers = ["Region", "Revenue", "Cost", "Margin %", "Launch date", "Notes"]
    for c, h in enumerate(headers, 1):
        cell = ws.cell(row=2, column=c, value=h)
        cell.font = Font(bold=True)
        cell.fill = PatternFill("solid", fgColor="BDD7EE")
        cell.border = Border(left=thin, right=thin, top=thick, bottom=thick)
        cell.alignment = Alignment(horizontal="center")
    rows = [
        ("North", 1250000.5, 830000, dt.date(2026, 1, 15), "Strong Q4"),
        ("South", 980500, 760250.75, dt.date(2026, 3, 2), "Pricing pressure"),
        ("East", 1630000, 990000, dt.date(2026, 5, 20), ""),
        ("West", 770000, 690000, dt.date(2026, 7, 1), "New office; long note text that should be clipped or wrap in the cell"),
    ]
    for r, (reg, rev, cost, d, note) in enumerate(rows, start=3):
        ws.cell(row=r, column=1, value=reg)
        ws.cell(row=r, column=2, value=rev).number_format = '"$"#,##0.00'
        ws.cell(row=r, column=3, value=cost).number_format = '"$"#,##0.00'
        ws.cell(row=r, column=4, value=(rev - cost) / rev).number_format = "0.0%"
        ws.cell(row=r, column=5, value=d).number_format = "yyyy-mm-dd"
        ws.cell(row=r, column=6, value=note)
        for c in range(1, 7):
            ws.cell(row=r, column=c).border = border
            if r % 2 == 0:
                ws.cell(row=r, column=c).fill = PatternFill("solid", fgColor="F2F2F2")
    ws.cell(row=8, column=1, value="Total").font = Font(bold=True)
    ws.cell(row=8, column=2, value="=SUM(B3:B6)").number_format = '"$"#,##0.00'
    ws.merge_cells("A10:B12")
    ws["A10"] = "Merged 2x3 block, wrapped & centred"
    ws["A10"].alignment = Alignment(wrap_text=True, horizontal="center", vertical="center")
    ws["A10"].fill = PatternFill("solid", fgColor="FFF2CC")
    ws["D10"] = "Red italic"
    ws["D10"].font = Font(italic=True, color="C00000")
    ws["E10"] = "Right"
    ws["E10"].alignment = Alignment(horizontal="right")
    ws["D11"] = -1234.5
    ws["D11"].number_format = "#,##0.00;[Red]-#,##0.00"
    ws["D12"] = "<script>window.__pwned=true;alert('xlsx')</script>"
    ws["E12"] = '<img src=x onerror="alert(1)">'
    for col, w in zip("ABCDEF", [14, 16, 16, 11, 13, 40]):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A3"

    ws2 = wb.create_sheet("Sales Data")
    ws2.append(["Order ID", "Date", "Customer", "Product", "Qty", "Unit price", "Total"])
    for c in range(1, 8):
        ws2.cell(row=1, column=c).font = Font(bold=True, color="FFFFFF")
        ws2.cell(row=1, column=c).fill = PatternFill("solid", fgColor="2E7D32")
    products = ["Widget", "Gadget", "Doohickey", "Gizmo", "Thingamajig"]
    base = dt.date(2026, 1, 1)
    for i in range(1, 2001):
        q, p = random.randint(1, 50), round(random.uniform(5, 500), 2)
        ws2.append([f"ORD-{i:05d}", base + dt.timedelta(days=i % 330), f"Customer {random.randint(1, 300)}", random.choice(products), q, p, round(q * p, 2)])
        ws2.cell(row=i + 1, column=2).number_format = "dd mmm yyyy"
        ws2.cell(row=i + 1, column=6).number_format = "#,##0.00"
        ws2.cell(row=i + 1, column=7).number_format = '"$"#,##0.00'
    ws2.freeze_panes = "A2"
    ws2.sheet_properties.tabColor = "2E7D32"

    ws3 = wb.create_sheet("Chart")
    ws3.append(["Month", "Visitors", "Signups"])
    for m in range(1, 13):
        ws3.append([dt.date(2026, m, 1).strftime("%b"), random.randint(2000, 9000), random.randint(100, 900)])
    bar = BarChart()
    bar.title = "Visitors per month"
    bar.add_data(Reference(ws3, min_col=2, min_row=1, max_row=13), titles_from_data=True)
    bar.set_categories(Reference(ws3, min_col=1, min_row=2, max_row=13))
    ws3.add_chart(bar, "E2")
    line = LineChart()
    line.title = "Signups"
    line.add_data(Reference(ws3, min_col=3, min_row=1, max_row=13), titles_from_data=True)
    ws3.add_chart(line, "E20")

    ws4 = wb.create_sheet("Image")
    ws4["A1"] = "A picture is anchored at B3:"
    img = XLImage(make_image(480, 270, "PNG in XLSX"))
    ws4.add_image(img, "B3")

    ws5 = wb.create_sheet("Wide")
    for r in range(1, 301):
        for c in range(1, 81):
            ws5.cell(row=r, column=c, value=r * c if r > 1 else f"Col {c}")

    hidden = wb.create_sheet("HiddenSheet")
    hidden["A1"] = "This sheet is hidden in Excel"
    hidden.sheet_state = "hidden"
    wb.save(GEN / "xlsx-formatted-multisheet.xlsx")


def build_xlsx_large(rows: int, name: str) -> None:
    from openpyxl import Workbook

    wb = Workbook(write_only=True)
    ws = wb.create_sheet("Transactions")
    ws.append(["ID", "Date", "Account", "Category", "Region", "Amount", "Tax", "Net", "Status", "Comment"])
    cats = ["Travel", "Software", "Hardware", "Payroll", "Marketing", "Facilities"]
    regions = ["NA", "EMEA", "APAC", "LATAM"]
    base = dt.date(2025, 1, 1)
    for i in range(1, rows + 1):
        amt = round(random.uniform(-500, 25000), 2)
        ws.append([i, base + dt.timedelta(days=i % 700), f"ACC-{random.randint(1000, 9999)}", random.choice(cats), random.choice(regions), amt, round(amt * 0.18, 2), round(amt * 0.82, 2), random.choice(["Open", "Closed", "Pending"]), f"Row {i} comment"])
    ws2 = wb.create_sheet("Lookup")
    for i in range(1, 501):
        ws2.append([i, f"Code {i}", random.random()])
    wb.save(GEN / name)


# --------------------------------------------------------------------------- invalid inputs
def build_invalid() -> None:
    good_docx = (GEN / "docx-formatting.docx").read_bytes()
    (BAD / "truncated.docx").write_bytes(good_docx[: int(len(good_docx) * 0.6)])
    (BAD / "random-bytes.xlsx").write_bytes(os.urandom(20000))
    (BAD / "plain-text-renamed.pptx").write_text("This is just a text file pretending to be a presentation.\n" * 50)
    (BAD / "empty.docx").write_bytes(b"")
    (BAD / "docx-renamed-as.xlsx").write_bytes(good_docx)
    (BAD / "legacy-or-encrypted.docx").write_bytes(bytes.fromhex("D0CF11E0A1B11AE1") + os.urandom(4096))
    (BAD / "notes.txt").write_text("unsupported extension")
    (BAD / "manual.pdf").write_bytes(b"%PDF-1.4\n%unsupported for this POC\n")

    # Structurally a ZIP with [Content_Types].xml but missing the main document part.
    with zipfile.ZipFile(BAD / "missing-main-part.docx", "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>')
        z.writestr("docProps/core.xml", "<x/>")

    # Valid main part but broken XML inside - parser must fail gracefully.
    src = zipfile.ZipFile(GEN / "xlsx-formatted-multisheet.xlsx")
    with zipfile.ZipFile(BAD / "malformed-xml.xlsx", "w", zipfile.ZIP_DEFLATED) as z:
        for item in src.infolist():
            data = src.read(item.filename)
            if item.filename == "xl/worksheets/sheet1.xml":
                data = data[: len(data) // 2]  # cut XML mid-element
            z.writestr(item, data)

    # Zip bomb: a tiny .xlsx that inflates to ~1 GiB.
    with zipfile.ZipFile(BAD / "zip-bomb.xlsx", "w", zipfile.ZIP_DEFLATED, compresslevel=9) as z:
        z.writestr("[Content_Types].xml", '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/></Types>')
        z.writestr("xl/workbook.xml", "<workbook/>")
        chunk = b" " * (1 << 20)
        with z.open("xl/worksheets/sheet1.xml", "w") as f:
            for _ in range(1024):
                f.write(chunk)

    # A .docx that carries a VBA project (macro payload must never execute).
    with zipfile.ZipFile(GEN / "docx-formatting.docx") as srcz, zipfile.ZipFile(GEN / "docx-with-vba-part.docx", "w", zipfile.ZIP_DEFLATED) as z:
        for item in srcz.infolist():
            z.writestr(item, srcz.read(item.filename))
        z.writestr("word/vbaProject.bin", bytes.fromhex("D0CF11E0A1B11AE1") + b"Attribute VB_Name = \"Evil\"\nSub AutoOpen()\nShell \"calc.exe\"\nEnd Sub\n")


def _docx_add_page_number(paragraph) -> None:
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    for fld_type in ("begin", "instr", "separate", "end"):
        run = OxmlElement("w:r")
        if fld_type == "instr":
            instr = OxmlElement("w:instrText")
            instr.set(qn("xml:space"), "preserve")
            instr.text = " PAGE "
            run.append(instr)
        else:
            fld = OxmlElement("w:fldChar")
            fld.set(qn("w:fldCharType"), fld_type)
            run.append(fld)
        paragraph._p.append(run)


def build_demo_samples() -> None:
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
    from docx.shared import Inches, Pt, RGBColor
    from pptx import Presentation
    from pptx.util import Inches as PInches, Pt as PPt
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    import xml.etree.ElementTree as ET

    # 1. Simple business DOCX
    d1 = Document()
    d1.add_heading("Executive Memo: Q4 Product Launch", 0)
    d1.add_paragraph("To: Leadership Team  |  From: Product Engineering  |  Date: December 2026")
    d1.add_paragraph("This memo summarizes readiness milestones for the client-side Office Preview release.")
    for item in ("Zero-upload architecture verified across DOCX, PPTX, and XLSX.", "Chrome-style multi-tab preview and local IndexedDB history enabled.", "All 54 automated E2E samples passing in Microsoft Edge."):
        d1.add_paragraph(item, style="List Bullet")
    t1 = d1.add_table(rows=4, cols=3)
    t1.style = "Table Grid"
    for c, h in enumerate(("Workstream", "Owner", "Status")):
        t1.rows[0].cells[c].text = h
        docx_shade(t1.rows[0].cells[c], "1F4E79")
    for r, row in enumerate((("DOCX Viewer", "Frontend", "Ready"), ("PPTX Viewer", "Frontend", "Ready"), ("XLSX Worker", "Core", "Ready")), 1):
        for c, val in enumerate(row):
            t1.rows[r].cells[c].text = val
    d1.save(GEN / "demo-business-simple.docx")

    # 2. Multi-page business DOCX (4 explicit pages + page numbers)
    d2 = Document()
    sec = d2.sections[0]
    sec.header.paragraphs[0].text = "Northwind Traders — FY2026 Annual Operations Review"
    fp = sec.footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    fp.text = "Page "
    _docx_add_page_number(fp)
    pages = [
        ("1. Executive Overview", "Northwind Traders delivered 18.4% year-over-year revenue growth across North America and EMEA."),
        ("2. Financial Highlights", "Gross margin improved by 210 bps due to supply-chain automation and regional fulfillment."),
        ("3. Regional Expansion", "Three new distribution hubs launched on schedule in Chicago, Rotterdam, and Singapore."),
        ("4. FY2027 Outlook", "Capital allocation prioritizes self-service analytics, resilience, and zero-trust security."),
    ]
    for idx, (title, body) in enumerate(pages):
        d2.add_heading(title, level=1)
        p = d2.add_paragraph(body + " " + LOREM)
        p.paragraph_format.space_after = Pt(8)
        if idx == 1:
            tbl = d2.add_table(rows=3, cols=3)
            tbl.style = "Table Grid"
            for c, h in enumerate(("Metric", "FY2025", "FY2026")):
                tbl.rows[0].cells[c].text = h
                docx_shade(tbl.rows[0].cells[c], "2B579A")
            for r, vals in enumerate((("Revenue", "$41.2M", "$48.8M"), ("Operating Margin", "14.1%", "16.2%")), 1):
                for c, v in enumerate(vals):
                    tbl.rows[r].cells[c].text = v
        if idx == 2:
            d2.add_picture(make_image(480, 220, "Regional Hubs", hue=90), width=Inches(4.5))
        if idx < len(pages) - 1:
            d2.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
    d2.save(GEN / "demo-business-multipage.docx")

    # 3. 3-slide PPTX
    p3 = Presentation()
    p3.slide_width, p3.slide_height = PInches(13.333), PInches(7.5)
    s1 = p3.slides.add_slide(p3.slide_layouts[0])
    s1.shapes.title.text = "Office Preview POC"
    s1.placeholders[1].text = "Client-Side Document Viewing in React"
    s2 = p3.slides.add_slide(p3.slide_layouts[5])
    s2.shapes.title.text = "Q4 Adoption Metrics"
    pptx_add_chart(s2, "bar", PInches(1), PInches(1.6), PInches(11), PInches(5), "Monthly Active Previews")
    s3 = p3.slides.add_slide(p3.slide_layouts[1])
    s3.shapes.title.text = "Key Takeaways"
    tf3 = s3.placeholders[1].text_frame
    tf3.text = "Zero server uploads — all parsing stays in browser memory"
    tf3.add_paragraph().text = "Multi-tab workspace preserves slide, sheet, and scroll state"
    tf3.add_paragraph().text = "IndexedDB history enables instant offline reopen"
    p3.save(GEN / "demo-deck-3slides.pptx")

    # 4. 10-slide PPTX
    p10 = Presentation()
    p10.slide_width, p10.slide_height = PInches(13.333), PInches(7.5)
    for i in range(1, 11):
        if i == 1:
            sl = p10.slides.add_slide(p10.slide_layouts[0])
            sl.shapes.title.text = "FY2026 Quarterly Business Review"
            sl.placeholders[1].text = "10-Slide Realistic Presentation Sample"
        elif i in (3, 7):
            sl = p10.slides.add_slide(p10.slide_layouts[5])
            sl.shapes.title.text = f"Slide {i}: Revenue & Margin Trend"
            pptx_add_chart(sl, "line" if i == 7 else "bar", PInches(1), PInches(1.6), PInches(11), PInches(5.2), f"Trend {i}")
        elif i == 5:
            sl = p10.slides.add_slide(p10.slide_layouts[5])
            sl.shapes.title.text = f"Slide {i}: Product Architecture"
            sl.shapes.add_picture(make_image(720, 420, "Architecture", hue=45), PInches(2.5), PInches(1.7), width=PInches(8))
        else:
            sl = p10.slides.add_slide(p10.slide_layouts[1])
            sl.shapes.title.text = f"Slide {i}: Operational Priorities"
            tf = sl.placeholders[1].text_frame
            tf.text = f"Priority {i}.1 — Customer experience and latency reduction"
            tf.add_paragraph().text = f"Priority {i}.2 — Security hardening and strict CSP isolation"
            tf.add_paragraph().text = f"Priority {i}.3 — Cross-format reliability on cold start"
    p10.save(GEN / "demo-deck-10slides.pptx")

    # Helper to inject cached <v> values into formula cells so SheetJS & our parser match 100%
    def cache_formula_values(xlsx_path: Path, cached_map: dict[tuple[str, str], float]) -> None:
        tmp = xlsx_path.with_suffix(".tmp.xlsx")
        ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
        ET.register_namespace("", ns)
        with zipfile.ZipFile(xlsx_path, "r") as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename.startswith("xl/worksheets/sheet") and item.filename.endswith(".xml"):
                    root = ET.fromstring(data)
                    changed = False
                    for c_el in root.findall(f".//{{{ns}}}c"):
                        ref = c_el.attrib.get("r", "")
                        key = (item.filename, ref)
                        if key in cached_map:
                            v_el = c_el.find(f"{{{ns}}}v")
                            if v_el is None:
                                v_el = ET.SubElement(c_el, f"{{{ns}}}v")
                            v_el.text = str(cached_map[key])
                            changed = True
                    if changed:
                        data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
                zout.writestr(item, data)
        tmp.replace(xlsx_path)

    # 5. Financial XLSX with frozen rows + frozen columns (B2) + cached formulas
    wb_fin = Workbook()
    ws_fin = wb_fin.active
    ws_fin.title = "P&L Forecast"
    ws_fin.freeze_panes = "B2"  # frozenRows=1, frozenCols=1
    thin = Side(style="thin", color="D0D7DE")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    cols = ["Line Item", "Q1 2026", "Q2 2026", "Q3 2026", "Q4 2026", "FY2026 Total"]
    for c, h in enumerate(cols, 1):
        cell = ws_fin.cell(row=1, column=c, value=h)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E79")
        cell.alignment = Alignment(horizontal="center")
        ws_fin.column_dimensions[chr(64 + c)].width = 18 if c == 1 else 15
    fin_rows = [
        ("Revenue", [1200000, 1350000, 1480000, 1650000]),
        ("COGS", [480000, 520000, 560000, 610000]),
        ("Gross Profit", [720000, 830000, 920000, 1040000]),
        ("Operating Expenses", [410000, 425000, 440000, 460000]),
        ("Operating Income", [310000, 405000, 480000, 580000]),
    ]
    cached_fin: dict[tuple[str, str], float] = {}
    for r, (label, vals) in enumerate(fin_rows, 2):
        ws_fin.cell(row=r, column=1, value=label).font = Font(bold=(r in (4, 6)))
        for c, v in enumerate(vals, 2):
            cell = ws_fin.cell(row=r, column=c, value=v)
            cell.number_format = '"$"#,##0'
            cell.border = border
        tot_cell = ws_fin.cell(row=r, column=6, value=f"=SUM(B{r}:E{r})")
        tot_cell.number_format = '"$"#,##0'
        tot_cell.font = Font(bold=True)
        tot_cell.border = border
        cached_fin[("xl/worksheets/sheet1.xml", f"F{r}")] = sum(vals)
    fin_path = GEN / "demo-financial-frozen.xlsx"
    wb_fin.save(fin_path)
    cache_formula_values(fin_path, cached_fin)

    # 6. 5-sheet sales XLSX with 5,000-row Transactions sheet + frozen panes + cached formulas
    wb_sales = Workbook()
    s_sum = wb_sales.active
    s_sum.title = "Executive Summary"
    s_sum["A1"] = "Regional Sales Rollup"
    s_sum["A1"].font = Font(size=14, bold=True)
    s_sum["A3"] = "Total Transactions"
    s_sum["B3"] = "=COUNTA(Transactions!A2:A5001)"
    s_sum["A4"] = "Total Revenue"
    s_sum["B4"] = "=SUM(Transactions!E2:E5001)"
    s_sum["B4"].number_format = '"$"#,##0.00'

    s_tx = wb_sales.create_sheet("Transactions")
    s_tx.freeze_panes = "B2"
    tx_headers = ["Order ID", "Region", "Category", "Units", "Amount"]
    for c, h in enumerate(tx_headers, 1):
        s_tx.cell(row=1, column=c, value=h).font = Font(bold=True)
    total_rev = 0.0
    regions = ("North", "South", "East", "West")
    cats = ("Cloud", "Enterprise", "Support", "Training")
    for i in range(1, 5001):
        amt = round(120.0 + (i % 47) * 35.5, 2)
        total_rev += amt
        s_tx.append([f"ORD-{10000 + i}", regions[i % 4], cats[i % 4], (i % 12) + 1, amt])

    for name in ("North", "South", "East"):
        ws_r = wb_sales.create_sheet(name)
        ws_r["A1"] = f"{name} Region Pipeline"
        ws_r["A2"] = "Q4 Target"
        ws_r["B2"] = 1250000
        ws_r["B2"].number_format = '"$"#,##0'

    sales_path = GEN / "demo-sales-5sheets-5k.xlsx"
    wb_sales.save(sales_path)
    cache_formula_values(sales_path, {
        ("xl/worksheets/sheet1.xml", "B3"): 5000,
        ("xl/worksheets/sheet1.xml", "B4"): round(total_rev, 2),
    })


if __name__ == "__main__":
    import sys
    import time

    demo_only = "--demo-only" in sys.argv
    if demo_only:
        t = time.time()
        build_demo_samples()
        print(f"demo-samples       {time.time() - t:6.1f}s")
    else:
        steps = [
            ("docx-formatting", build_docx_formatting),
            ("docx-large", build_docx_large),
            ("docx-security", build_docx_security),
            ("docx-altchunk", build_docx_altchunk),
            ("pptx-mixed", build_pptx_mixed),
            ("pptx-large", build_pptx_large),
            ("pptx-security", build_pptx_security),
            ("xlsx-formatted", build_xlsx_formatted),
            ("xlsx-large-100k", lambda: build_xlsx_large(100_000, "xlsx-large-100k-rows.xlsx")),
            ("xlsx-large-300k", lambda: build_xlsx_large(300_000, "xlsx-large-300k-rows.xlsx")),
            ("demo-samples", build_demo_samples),
            ("invalid", build_invalid),
        ]
        for name, fn in steps:
            t = time.time()
            fn()
            print(f"{name:18s} {time.time() - t:6.1f}s")
    for folder in (GEN, BAD):
        for f in sorted(folder.iterdir()):
            print(f"{f.relative_to(ROOT)!s:55s} {f.stat().st_size / 1024:10.1f} KB")
