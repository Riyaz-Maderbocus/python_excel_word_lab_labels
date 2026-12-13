from docx import Document
from docx.shared import Cm, Pt
from docx.enum.table import WD_ROW_HEIGHT_RULE
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

doc = Document()

for section in doc.sections:
    section.top_margin = Cm(0.5)
    section.bottom_margin = Cm(0.43)
    section.left_margin = Cm(1.55)
    section.right_margin = Cm(1.55)

# Create a 17-row by 9-column table
table = doc.add_table(rows=33, cols=9)
table.allow_autofit = False

# Remove all default cell padding (top, bottom, left, right) so spacer cells don't expand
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
        # Shrink paragraph font size in spacer rows so line-height doesn't force expansion
        for cell in row.cells:
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            run = p.add_run()
            run.font.size = Pt(1)

print(len(table.rows[0].cells))

for n in range (len(table.rows[0].cells)):
    table.rows[0].cells[n].text = "Test"
doc.save("output.docx")
