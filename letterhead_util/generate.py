from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

# Create document
doc = Document()

def format_paragraph(paragraph, after=6, line_spacing=1.15, align=None):
    """Format paragraph with spacing and alignment."""
    paragraph.paragraph_format.space_after = Pt(after)
    paragraph.paragraph_format.line_spacing = line_spacing
    if align:
        paragraph.alignment = align

def set_table_borders(table):
    """Set borders for all cells in table."""
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                pass  # Borders are set by default


# ---------- Page setup ----------
section = doc.sections[0]
section.page_height = Inches(11.69)
section.page_width = Inches(8.27)
section.top_margin = Inches(0.8)
section.bottom_margin = Inches(0.8)
section.left_margin = Inches(0.85)
section.right_margin = Inches(0.85)

# ---------- Base style ----------
style = doc.styles["Normal"]
style.font.name = "Times New Roman"
style._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
style.font.size = Pt(11)


def shade_cell(cell, fill: str):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), fill)
    tc_pr.append(shd)


def set_run_font(run, size=11, bold=False, italic=False, color=None):
    run.font.name = "Times New Roman"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    if color:
        run.font.color.rgb = RGBColor(*color)


def add_title(title: str, subtitle: str | None = None):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(4)
    run = p.add_run(title)
    set_run_font(run, size=16, bold=True)

    if subtitle:
        p2 = doc.add_paragraph()
        p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p2.paragraph_format.space_after = Pt(12)
        run2 = p2.add_run(subtitle)
        set_run_font(run2, size=11, italic=True)


def add_section_heading(number: str, heading: str):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(5)
    run1 = p.add_run(f"{number}. ")
    set_run_font(run1, size=12, bold=True)
    run2 = p.add_run(heading)
    set_run_font(run2, size=12, bold=True)


def add_body(text: str, first_line_indent=0.25):
    p = doc.add_paragraph()
    format_paragraph(
        p, after=6, line_spacing=1.15, align=WD_ALIGN_PARAGRAPH.JUSTIFY
    )
    p.paragraph_format.first_line_indent = Inches(first_line_indent)
    run = p.add_run(text)
    set_run_font(run, size=11)


def add_bullet(text: str):
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.left_indent = Inches(0.28)
    run = p.add_run(text)
    set_run_font(run, size=11)


def add_fee_table():
    rows = [
        ("Japanese Language Course", "NPR 1,500 per month"),
        ("Processing, Translation, Documentation & Correspondence", "NPR 15,000"),
        ("Courier Charge", "As per actual courier charge"),
        ("Other Expenses", "As per requirement"),
        ("Service Charge", "NPR 15,000"),
    ]

    table = doc.add_table(rows=1, cols=2)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = "Table Grid"
    set_table_borders(table)

    hdr = table.rows[0].cells
    for idx, text in enumerate(("Service", "Fee")):
        hdr[idx].text = ""
        p = hdr[idx].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(text)
        set_run_font(r, size=11, bold=True)
        shade_cell(hdr[idx], "D9EAF7")
        hdr[idx].vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

    for service, fee in rows:
        cells = table.add_row().cells
        cells[0].text = ""
        p0 = cells[0].paragraphs[0]
        p0.alignment = WD_ALIGN_PARAGRAPH.LEFT
        r0 = p0.add_run(service)
        set_run_font(r0, size=11)

        cells[1].text = ""
        p1 = cells[1].paragraphs[0]
        p1.alignment = WD_ALIGN_PARAGRAPH.LEFT
        r1 = p1.add_run(fee)
        set_run_font(r1, size=11)

        for c in cells:
            c.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

    doc.add_paragraph()


def add_team_table():
    data = [
        (1, "Mr. Pradeep Puri", "Managing Director"),
        (2, "Mr. Kamal Mani Gautam", "Counselor"),
        (3, "Asha Chaudhary", "Counselor"),
        (4, "Pramila Puri", "Language Instructor"),
        (5, "Ganesh Kumar Shrestha", "Language Instructor"),
        (6, "Bandana Giri", "Language Instructor"),
        (7, "Preeti Giri", "Receptionist"),
    ]

    table = doc.add_table(rows=1, cols=3)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = "Table Grid"
    set_table_borders(table)

    widths = [0.7, 3.6, 2.2]
    headers = ["S.N", "Name", "Designation"]
    for i, text in enumerate(headers):
        cell = table.rows[0].cells[i]
        cell.width = Inches(widths[i])
        cell.text = ""
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER if i == 0 else WD_ALIGN_PARAGRAPH.LEFT
        r = p.add_run(text)
        set_run_font(r, size=11, bold=True)
        shade_cell(cell, "D9EAF7")
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

    for sn, name, designation in data:
        row = table.add_row().cells
        entries = [str(sn), name, designation]
        for i, value in enumerate(entries):
            row[i].text = ""
            p = row[i].paragraphs[0]
            p.alignment = (
                WD_ALIGN_PARAGRAPH.CENTER if i == 0 else WD_ALIGN_PARAGRAPH.LEFT
            )
            r = p.add_run(value)
            set_run_font(r, size=11)
            row[i].vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

    doc.add_paragraph()


def add_footer_note():
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(10)
    run = p.add_run("Prepared from the provided service charter source pages.")
    set_run_font(run, size=9, italic=True)


# ---------- Document content ----------
add_title("SERVICE CHARTER", "Japanese Language Consultancy Pvt. Ltd.")

add_section_heading("1", "Name of the Company")
add_body("Japanese Language Consultancy Pvt. Ltd.", first_line_indent=0)

add_section_heading("2", "Introduction")
add_body(
    "Japanese Language Consultancy Pvt. Ltd. was established in 2063 BS. The company is located in Kathmandu Metropolitan City–10, Baneshwor, Kathmandu, Nepal. It offers Japanese language courses for students who wish to pursue further studies in Japan, as well as for individuals who want to learn the Japanese language for other purposes. The company also provides consultancy services for students seeking enrollment in various Japanese institutions."
)

add_section_heading("3", "Objective")
add_bullet(
    "To provide Japanese language classes for students intending to pursue further study in Japan and for learners who wish to study the language for other purposes."
)
add_bullet(
    "To provide consultancy services related to further study, documentation, visa processing, and related client support services."
)

add_section_heading("4", "Working Area")
add_body(
    "The organization provides services to Nepalese students from across Nepal who intend to learn the Japanese language. Its office is located at New Baneshwor, Kathmandu-10, Nepal."
)

p = doc.add_paragraph()
format_paragraph(p, after=4, line_spacing=1.15)
r = p.add_run("Services include:")
set_run_font(r, size=11, bold=True, italic=True)

for item in [
    "Japanese Language Course (Regular Classes, Private Classes, Special Incentive Classes)",
    "Translation",
    "Japanese Language Proficiency Test preparation classes",
    "Study in Japan counseling",
]:
    add_bullet(item)

add_section_heading("5", "Working Process")
add_body(
    "Japanese Language Consultancy takes pride in presenting itself as a pioneer institute for Japanese language classes. Its working process is supported by the following facilities and institutional strengths:"
)
for item in [
    "Professional Japanese language teachers who are highly qualified to teach the language",
    "Digital lab and online communication practice through hi-tech software",
    "Library facilities within the premises",
    "Unlimited self-access and broadband internet facilities",
    "Friendly and supportive staff members available for assistance at any time",
    "Qualified professional counselors",
    "Instruction through hi-tech multimedia",
]:
    add_bullet(item)

add_section_heading("6", "Fees")
add_body("Students may pay their fees in installments.", first_line_indent=0)

p = doc.add_paragraph()
format_paragraph(p, after=6, line_spacing=1.15)
r = p.add_run("Fee structure of services:")
set_run_font(r, size=11, bold=True, italic=True)

add_fee_table()

add_section_heading("7", "Dedicated Team Members")
add_team_table()

add_footer_note()

output_path = "service_charter_formatted.docx"
doc.save(output_path)
print(output_path)


def main():
    """Main function for generate module."""
    # The document generation logic runs at module import
    # This function exists for consistency with other modules
    return 0
