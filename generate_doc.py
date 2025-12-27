from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH

doc = Document()
style = doc.styles['Normal']
style.font.name = 'Times New Roman'
style.font.size = Pt(12)

def add_centered(text, bold=False, size=12):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(text)
    run.bold = bold
    run.font.size = Pt(size)

def write_cell(cell, text, bold=False):
    cell.text = ""
    p = cell.paragraphs[0]
    run = p.add_run(text)
    run.bold = bold

def write_mixed(cell, parts):
    cell.text = ""
    p = cell.paragraphs[0]
    for text, is_bold in parts:
        run = p.add_run(text)
        run.bold = is_bold

add_centered("FORM ‘A’", True, 14)
add_centered("MEDIATION APPLICATION FORM", True, 14)
add_centered("[REFER RULE 3(1)]",True)
add_centered("Mumbai District Legal Services Authority")
add_centered("City Civil Court, Mumbai")

doc.add_paragraph()

table = doc.add_table(rows=1, cols=3)
table.style = "Table Grid"

for row in table.rows:
    row.cells[0].width = Inches(0.6)
    row.cells[1].width = Inches(2.4)
    row.cells[2].width = Inches(3.0)

cells = table.rows[0].cells
merged = cells[0].merge(cells[2])
write_cell(merged, "DETAILS OF PARTIES:", True)

row = table.add_row().cells
write_cell(row[0], "1", True)
write_cell(row[1], "Name of Applicant", True)
write_cell(row[2], "{{client_name}}", True)

row = table.add_row().cells
merged = row[1].merge(row[2])
write_cell(merged, "Address and contact details of Applicant", True)

row = table.add_row().cells
write_cell(row[0], "1", True)
write_cell(row[1], "Address", True)
write_mixed(
    row[2],
    [
        ("REGISTERED ADDRESS:\n", True),
        ("{{branch_address}}\n\n", False),
        ("CORRESPONDENCE BRANCH ADDRESS:\n", True),
        ("{{branch_address}}", False),
    ]
)

row = table.add_row().cells
write_cell(row[1], "Telephone No.", True)
write_cell(row[2], "{{mobile}}")

row = table.add_row().cells
write_cell(row[1], "Mobile No.", True)

row = table.add_row().cells
write_cell(row[1], "Email ID", True)
write_cell(row[2], "info@kslegal.co.in")

row = table.add_row().cells
write_cell(row[0], "2", True)
merged = row[1].merge(row[2])
write_cell(merged, "Name, Address and Contact details of Opposite Party:", True)

row = table.add_row().cells
merged = row[1].merge(row[2])
write_cell(merged, "Address and contact details of Defendant/s", True)

row = table.add_row().cells
write_cell(row[1], "Name", True)
write_cell(row[2], "{{customer_name}}")

row = table.add_row().cells
write_cell(row[1], "Address", True)
write_mixed(
    row[2],
    [
        ("REGISTERED ADDRESS:\n", True),
        ("{% if address1 and address1 != "" %}{{address1}} {% else %} ________________ {%endif %}\n\n", False),

        ("CORRESPONDENCE ADDRESS:\n", True),
        ("{% if address1 and address1 != "" %}{{address1}} {% else %} ________________ {%endif %}", False),
    ]
)

row = table.add_row().cells
write_cell(row[1], "Telephone No.", True)

row = table.add_row().cells
write_cell(row[1], "Mobile No.", True)

row = table.add_row().cells
write_cell(row[1], "Email ID", True)

row = table.add_row().cells
merged = row[0].merge(row[2])
write_cell(merged, "DETAILS OF DISPUTE:", True)

row = table.add_row().cells
merged = row[0].merge(row[2])

merged.text = ""
p = merged.paragraphs[0]
p.alignment = WD_ALIGN_PARAGRAPH.CENTER

run = p.add_run("THE COMM. COURTS (PRE-INSTITUTION SETTLEMENT) RULES, 2018")
run.bold = True
run.underline = True

row = table.add_row().cells
merged = row[1].merge(row[2])
write_cell(
    merged,
    "Nature of disputes as per section 2(1)(c) of the Commercial Courts Act, 2015 (4 of 2016):",
    True,
)

doc.save("Mediation_Application_Form.docx")
