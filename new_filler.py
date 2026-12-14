import math
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_ROW_HEIGHT_RULE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from docx.shared import Cm, Pt


def fill_labels(data_list, output_name="test"):
    doc = Document()

    for section in doc.sections:
        # Optional: Uncomment the two lines below if you are printing on A4 paper (standard in the UK)
        # section.page_width = Cm(21.0)
        # section.page_height = Cm(29.7)
        section.top_margin = Cm(0.5)
        section.bottom_margin = Cm(0.43)
        section.left_margin = Cm(1.95)
        section.right_margin = Cm(1.95)
        section.header_distance = Cm(0)
        section.footer_distance = Cm(0)

    # 33 rows x 9 cols creates a 17x5 grid of 85 label boxes (with spacer rows/cols)
    num_label_rows = 17
    num_label_cols = 5
    total_table_rows = (num_label_rows * 2) - 1  # 33
    total_table_cols = (num_label_cols * 2) - 1  # 9

    # table = doc.add_table(rows=total_table_rows, cols=total_table_cols, style="Table Grid")
    table = doc.add_table(rows=total_table_rows, cols=total_table_cols)
    table.allow_autofit = False

    # Remove all default cell padding so spacer cells stay exact and text has maximum room
    tblPr = table._tbl.tblPr
    cell_margins = parse_xml(
        f'<w:tblCellMar {nsdecls("w")}>'
        '<w:top w:w="0" w:type="dxa"/>'
        '<w:bottom w:w="0" w:type="dxa"/>'
        '<w:left w:w="0" w:type="dxa"/>'
        '<w:right w:w="0" w:type="dxa"/>'
        "</w:tblCellMar>"
    )
    tblPr.append(cell_margins)

    # 1. Set alternating column widths (3.3 cm and 0.33 cm)
    for col_idx in range(total_table_cols):
        col_width = Cm(3.3) if col_idx % 2 == 0 else Cm(0.33)
        table.columns[col_idx].width = col_width
        for cell in table.columns[col_idx].cells:
            cell.width = col_width

    # 2. Set alternating row heights (1.3 cm and 0.3 cm)
    for row_idx in range(total_table_rows):
        row = table.rows[row_idx]
        row.height_rule = WD_ROW_HEIGHT_RULE.EXACTLY

        if row_idx % 2 == 0:
            row.height = Cm(1.3)
        else:
            row.height = Cm(0.3)
            for cell in row.cells:
                p = cell.paragraphs[0]
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(0)
                run = p.add_run()
                run.font.size = Pt(1)

    # Helper function to populate and format a label box
    def fill_label_box(cell, lines, font_size=7, font_name="Aptos (Body)"):
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.0

        for i, line in enumerate(lines):
            if i > 0:
                p.add_run().add_break()
            run = p.add_run(line)
            run.font.name = font_name
            run.font.size = Pt(font_size)
            if i == 0:
                run.bold = True

    # Helper to check for float NaN, None, or string "nan"
    def is_nan(val):
        return (
            val is None
            or (isinstance(val, float) and math.isnan(val))
            or str(val).strip().lower() == "nan"
        )

    # Populate up to 85 label boxes left-to-right, row-by-row
    for n, item in enumerate(data_list[: num_label_rows * num_label_cols]):
        if is_nan(item[1]):
            sample_lines = []
        else:
            sample_lines = [
                "" if is_nan(val) else str(val) for val in item[1:5]
            ]

        r = (n // num_label_cols) * 2
        c = (n % num_label_cols) * 2

        fill_label_box(table.cell(r, c), sample_lines)

    last_p = doc.add_paragraph()
    pf = last_p.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    # pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    pf.line_spacing = Pt(1)
    run = last_p.add_run(" ")
    run.font.size = Pt(1)

    doc.save(f"{output_name}.docx")


