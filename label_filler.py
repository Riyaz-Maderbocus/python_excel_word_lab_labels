from docx import Document
from docx.shared import Cm, Pt
from docx.enum.table import WD_ROW_HEIGHT_RULE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.enum.text import WD_LINE_SPACING
# from docx.enum.text import WD
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
import math


def fill_labels(data_list):

    doc = Document()

    for section in doc.sections:
        section.top_margin = Cm(0.5)
        section.bottom_margin = Cm(0.43)
        section.left_margin = Cm(1.95)
        section.right_margin = Cm(1.95)
        section.header_distance = Cm(0)
        section.footer_distance = Cm(0)
    # Create a 17-row by 9-column table (creates a 9x5 grid of 45 label boxes)
    table = doc.add_table(rows=33, cols=9)
    table.allow_autofit = False



    # Remove all default cell padding so spacer cells stay exact and text has maximum room
    tblPr = table._tbl.tblPr
    cell_margins = parse_xml(
        f'<w:tblCellMar {nsdecls("w")}>'
        '<w:top w:w="0" w:type="dxa"/>'
        '<w:bottom w:w="0" w:type="dxa"/>'
        '<w:left w:w="0" w:type="dxa"/>'
        '<w:right w:w="0" w:type="dxa"/>'
        '</w:tblCellMar>'
    )
    tblPr.append(cell_margins)

    # ADJUST WIDTHS AND HEIGHTS OF LABELS HERE
    # 1. Set alternating column widths (3.3 cm and 0.33 cm)
    for col_idx in range(9):
        col_width = Cm(3.3) if col_idx % 2 == 0 else Cm(0.33)
        table.columns[col_idx].width = col_width
        for cell in table.columns[col_idx].cells:
            cell.width = col_width

    # 2. Set alternating row heights (1.3 cm and 0.3 cm)
    for row_idx in range(33):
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
        p.paragraph_format.line_spacing = 1.0  # Tight single spacing so 4 lines fit inside 1.3 cm

        for i, line in enumerate(lines):
            if i > 0:
                p.add_run().add_break()  # Soft line break keeps all 4 lines in one tight paragraph
            run = p.add_run(line)
            run.font.name = font_name
            run.font.size = Pt(font_size)
            if i == 0:
                run.bold = True  # Bold the first line (project name)



    # # Example data for one box
    # # sample_lines = [
    # #     "PROJECT ISO-G-001-001",
    # #     "ISO-G-001-001-07",
    # #     f"Filtered tAK – Aliquot {aliquot_number}",
    # #     "10 Dec 2026"
    # # ]


    # # Populate all 45 label boxes (even rows 0, 2, ..., 16 and even cols 0, 2, 4, 6, 8)

    print(f"length of data list is {len(data_list)}")
    print(data_list[0])
    print(data_list[len(data_list)-1])
    for n in range(0, len(data_list)):
        if data_list[n][1] != "nan":
            sample_lines = [data_list[n][1], data_list[n][2], data_list[n][3], data_list[n][4]]
        else: 
            sample_lines = ["","", "", ""]
        # print(sample_lines)
        # if data_list[n][1]
        # print(n)
        # if (data_list[n][1]) != "nan":
        #     sample_lines = [
        #         str([data_list][n][1]),
        #         str([data_list][n][2]),
        #         str([data_list][n][3]),
        #         str([data_list][n][4]),
        #     ]
        # else:
        #     sample_lines = ["","","",""]

        # print(sample_lines)

        for r in range(0, 33, 2):
            for c in range(0, 9, 2):
                print(f"row is {r} and col is {c}")
                print(sample_lines)
                # fill_label_box(table.cell(r, c), sample_lines)
                # print(f"row is {r} and column is {c}")
                # sample_lines = ["a", "b", "c", "d"]
                # fill_label_box(table.cell(r,c), sample_lines)
                pass

    # for r in range(0, 33, 2):
    #     for c in range(0, 9, 2):

    #         for n in range(0, len(data_list)):
    #             if (data_list[n][1])!="nan":
    #                 print("not nan")
    #             else:
    #                 print("nan")
                #     sample_lines = [
                #         str(data_list[n][1]),
                #         str(data_list[n][2]),
                #         str(data_list[n][3]),
                #         str(data_list[n][4]),
                #     ]
                #     fill_label_box(table.cell(r, c), sample_lines)
                # else:
                #     sample_lines = [" "," ", " ", " "]
                #     fill_label_box(table.cell(r, c), sample_lines)
    #         # sample_lines = [
    #         #     "X-PROJECT ISO-G-001-001",
    #         #     "ISO-G-001-001-07",
    #         #     f"Filtered tAK – Aliquot {aliquot_number}",
    #         #     "10 Dec 2026"
    #         # ]
    #         # fill_label_box(table.cell(r, c), sample_lines)
    #         # aliquot_number += 1


    # last_p = doc.add_paragraph()
    # pf = last_p.paragraph_format
    # pf.space_before = Pt(0)
    # pf.space_after = Pt(0)
    # # pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    # pf.line_spacing = Pt(1)
    # run = last_p.add_run(" ")
    # run.font.size = Pt(1)

    # doc.save(f"{output_name}.docx")
    doc.save(f"smeg.docx")
