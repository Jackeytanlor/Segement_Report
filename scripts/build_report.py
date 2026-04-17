import argparse
import json
from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


DEFAULT_STYLE = {
    "title_font_size": 22,
    "subtitle_font_size": 11,
    "body_font_size": 10.5,
    "table_header_fill": "D9E2F3",
    "accent_color": "1F4E79",
    "body_font": "Calibri",
}


def load_json(path):
    return json.loads(Path(path).read_text(encoding="utf-8"))


def load_style(style_path):
    if not style_path:
        return DEFAULT_STYLE.copy()

    style = DEFAULT_STYLE.copy()
    style.update(load_json(style_path))
    return style


def set_cell_shading(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), fill)
    tc_pr.append(shd)


def apply_base_styles(document, style):
    normal = document.styles["Normal"]
    normal.font.name = style["body_font"]
    normal.font.size = Pt(style["body_font_size"])

    for heading_name, size in [("Heading 1", 16), ("Heading 2", 13), ("Heading 3", 11)]:
        heading = document.styles[heading_name]
        heading.font.name = style["body_font"]
        heading.font.size = Pt(size)
        heading.font.bold = True
        heading.font.color.rgb = RGBColor.from_string(style["accent_color"])


def add_cover(document, meta, style):
    title = document.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_run = title.add_run(meta.get("title", "Segment Report"))
    title_run.bold = True
    title_run.font.size = Pt(style["title_font_size"])

    subtitle_text = meta.get("subtitle")
    if subtitle_text:
        subtitle = document.add_paragraph()
        subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
        subtitle_run = subtitle.add_run(subtitle_text)
        subtitle_run.font.size = Pt(style["subtitle_font_size"])

    author_text = meta.get("author")
    if author_text:
        author = document.add_paragraph()
        author.alignment = WD_ALIGN_PARAGRAPH.CENTER
        author.add_run(author_text)

    document.add_page_break()


def add_table(document, block, style):
    if block.get("title"):
        document.add_paragraph(block["title"], style="Heading 3")

    headers = block["headers"]
    rows = block["rows"]
    table = document.add_table(rows=1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = "Table Grid"

    header_cells = table.rows[0].cells
    for index, value in enumerate(headers):
        header_cells[index].text = str(value)
        set_cell_shading(header_cells[index], style["table_header_fill"])

    for row in rows:
        cells = table.add_row().cells
        for index, value in enumerate(row):
            cells[index].text = str(value)


def build_report(input_path, output_path, style_path=None):
    payload = load_json(input_path)
    style = load_style(style_path)

    document = Document()
    section = document.sections[0]
    section.top_margin = Inches(0.8)
    section.bottom_margin = Inches(0.8)
    section.left_margin = Inches(0.8)
    section.right_margin = Inches(0.8)

    apply_base_styles(document, style)
    add_cover(document, payload.get("meta", {}), style)

    for block in payload.get("sections", []):
        block_type = block["type"]
        if block_type == "heading":
            level = int(block.get("level", 1))
            document.add_paragraph(block["text"], style=f"Heading {level}")
        elif block_type == "paragraph":
            document.add_paragraph(block["text"])
        elif block_type == "bullet_list":
            for item in block.get("items", []):
                document.add_paragraph(item, style="List Bullet")
        elif block_type == "table":
            add_table(document, block, style)
        else:
            raise ValueError(f"Unsupported block type: {block_type}")

    output = Path(output_path)
    output.parent.mkdir(parents=True, exist_ok=True)
    document.save(output)


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--input", required=True)
    parser.add_argument("--output", required=True)
    parser.add_argument("--style", required=False)
    args = parser.parse_args()
    build_report(args.input, args.output, args.style)


if __name__ == "__main__":
    main()
