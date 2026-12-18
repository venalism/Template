"""Build an editable Word copy from MiKTeX's positioned PDF text."""
import os
from pathlib import Path
import subprocess
import sys
import tempfile
import xml.etree.ElementTree as ET

try:
    from docx import Document
    from docx.shared import Pt
except ImportError:
    sys.exit("Ekspor DOCX memerlukan python-docx. Gunakan Python dengan paket tersebut.")

LEFT = 90
TOP = 16


def value(node, key):
    return round(float(node.get(key)))


def text(node):
    return "".join(node.itertext()).strip()


def lines(page):
    items = [n for n in page if n.tag == "image" or (n.tag == "text" and text(n))]
    rows = []
    for node in sorted(items, key=lambda n: value(n, "top")):
        if not rows or value(node, "top") - value(rows[-1][0], "top") > 2:
            rows.append([])
        rows[-1].append(node)
    return [sorted(row, key=lambda n: value(n, "left")) for row in rows]


def paragraph(doc, height, gap=0):
    p = doc.add_paragraph()
    fmt = p.paragraph_format
    fmt.space_before = Pt(max(0, gap))
    fmt.space_after = Pt(0)
    fmt.line_spacing = Pt(height)
    fmt.widow_control = False
    return p


def render_line(doc, row, fonts, folder, cursor):
    y = value(row[0], "top")
    height = max(value(n, "height") for n in row) + 3
    p = paragraph(doc, height, y - cursor)
    fmt = p.paragraph_format
    fmt.left_indent = Pt(max(0, value(row[0], "left") - LEFT))
    for i, node in enumerate(row):
        if i:
            fmt.tab_stops.add_tab_stop(Pt(max(1, value(node, "left") - LEFT)))
            p.add_run("\t")
        if node.tag == "image":
            image = folder / Path(node.get("src")).name
            p.add_run().add_picture(str(image), Pt(value(node, "width")), Pt(value(node, "height")))
            continue
        font = fonts[node.get("font")]
        run = p.add_run(text(node))
        run.bold = node.find(".//b") is not None
        run.italic = node.find(".//i") is not None
        run.font.size = Pt(value(font, "size"))
        if "Mono" in font.get("family", "") or "CMTT" in font.get("family", ""):
            run.font.name = "Courier New"
    return max(y, cursor) + height


def testing_table(doc, rows, start, cursor):
    """Reassemble the five columns and wrapped cells of the MORRIS test table."""
    header = rows[start]
    xs = [value(n, "left") for n in header]
    data = []
    end = start
    while end < len(rows):
        row = rows[end]
        if any(n.tag != "text" or value(n, "height") > 10 for n in row):
            break
        if end > start and value(row[0], "top") - value(rows[end-1][0], "top") > 16:
            data.append([])
        if not data:
            data.append([])
        data[-1].extend(row)
        end += 1
    if end == start:
        raise ValueError("Format tabel pengujian tidak dikenali.")
    paragraph(doc, max(1, value(header[0], "top") - cursor))
    table = doc.add_table(rows=len(data), cols=5)
    table.style = "Table Grid"
    table.autofit = False
    widths = [b-a for a, b in zip(xs, xs[1:] + [530])]
    for col, width in zip(table.columns, widths):
        col.width = Pt(width)
    for index, group in enumerate(data):
        cells = table.rows[index].cells
        values = [[] for _ in cells]
        for node in group:
            col = min(range(5), key=lambda i: abs(xs[i]-value(node, "left")))
            values[col].append(text(node))
        for cell, width, content in zip(cells, widths, values):
            cell.width = Pt(width)
            p = cell.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.0
            run = p.add_run(" ".join(content))
            run.bold = index == 0
            run.font.size = Pt(10)
    return end, value(rows[end-1][0], "top") + 13


def build(xml):
    doc = Document()
    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(12)
    section = doc.sections[0]
    section.page_width, section.page_height = Pt(595.3), Pt(841.9)
    section.left_margin, section.right_margin = Pt(LEFT), Pt(36)
    section.top_margin, section.bottom_margin = Pt(TOP), Pt(10)
    fonts = {}
    pages = ET.parse(xml).findall("page")
    if not pages:
        raise ValueError("PDF tidak memiliki halaman.")
    for number, page in enumerate(pages):
        fonts.update({n.get("id"): n for n in page.findall("fontspec")})
        rows = lines(page)
        spacer = paragraph(doc, 1)
        spacer.paragraph_format.page_break_before = number > 0
        cursor = TOP + 1
        i = 0
        while i < len(rows):
            row = rows[i]
            if len(row) == 5 and text(row[0]) == "Fitur" and text(row[-1]) == "Status":
                i, cursor = testing_table(doc, rows, i, cursor)
            else:
                cursor = render_line(doc, row, fonts, xml.parent, cursor)
                i += 1
    return doc


def export(converter, pdf, target):
    target.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(dir=target.parent) as work:
        xml = Path(work) / "layout.xml"
        subprocess.run([converter, "-q", "-xml", "-zoom", "1", str(pdf), str(xml)], check=True)
        draft = Path(work) / "report.docx"
        build(xml).save(draft)
        if not any(p.text.strip() for p in Document(draft).paragraphs):
            raise ValueError("Tidak ada teks yang bisa diedit.")
        os.replace(draft, target)


if __name__ == "__main__":
    export(sys.argv[1], Path(sys.argv[2]).resolve(), Path(sys.argv[3]).resolve())
