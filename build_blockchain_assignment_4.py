#!/usr/bin/env python3
"""Build Assignment 04 (Blockchain Technology) as DOCX and PDF."""

import base64
import glob
import html
import os
import subprocess
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor

WORK_DIR = "/home/jibran/Desktop/assignments/Introduction to Blockchain Technology"
LOGO_PATH = os.path.join(WORK_DIR, "szabist_logo-000.png")
SOL_PATH = os.path.join(WORK_DIR, "StudentRecords.sol")
DOCX_PATH = os.path.join(WORK_DIR, "Assignment_04_Blockchain_Technology.docx")
HTML_PATH = "/tmp/opencode/blockchain_assignment_4.html"
PDF_PATH = os.path.join(WORK_DIR, "Assignment_04_Blockchain_Technology.pdf")
CHROME = "/home/jibran/.cache/ms-playwright/chromium-1259/chrome-linux64/chrome"

STUDENT_NAME = "Jibran Sarwar"
STUDENT_ID = "2212335"
INSTRUCTOR = "Mr.ShahabKhan"
DUE_DATE = "24 Dec,2026"
REPO_URL = "https://github.com/jibran-jpeg/Assignment-04-Blockchain-Technology"

with open(SOL_PATH, "r", encoding="utf-8") as fh:
    SOL_CODE = fh.read().rstrip("\n")

QUESTION_LINES = [
    ("Q: ", True),
    ("You are tasked with creating a Solidity smart contract to manage student information. The contract should store the details of a student, including their id, name, age, and department.", False),
]
TASK_ITEMS = [
    ("1. ", "Define a struct called Student with the following properties: id (uint), name (string), age (uint), department (string)."),
    ("2. ", "Implement the following functions: a function to add a new student's data and a function to update an existing student's data."),
]
REQ_ITEMS = [
    "The functions should ensure data is only updated or accessed if the student exists.",
    "The contract should handle adding and updating data correctly.",
]
INSTRUCTION_ITEMS = [
    "Compile and deploy the contract using an Ethereum development environment such as Remix.",
    "Take a screenshot of the working contract after adding, updating and retrieving student data.",
    "Upload the contract code and screenshot to GCR and the GitHub repository, and share the repository link in the submission.",
]
ANSWER_INTRO = (
    "The contract keeps one record per registration number. A struct named Student groups the four "
    "fields required by the question, and a mapping from uint to Student stores each record under its id. "
    "Solidity mappings return zero values for keys that were never written, so a second mapping, "
    "studentExists, records whether an id has actually been added. Both updateStudent and getStudent "
    "check that flag before touching the stored struct, while addStudent rejects ids that already exist."
)
DESIGN_POINTS = [
    ("addStudent: ", "Checks that the id is free and that the name, age and department are valid, then writes the new Student struct and sets studentExists[_id] to true. It also emits a StudentAdded event for off-chain tracking."),
    ("updateStudent: ", "Calls require(studentExists[_id], \"Student does not exist\") before changing the name, age and department. The id field itself is not modified, so the mapping key remains tied to the same student."),
    ("getStudent: ", "Returns the complete Student struct only when the id exists. If the id has not been added, the call reverts with \"Student does not exist\"."),
    ("hasStudent: ", "Read-only helper that reports whether an id has been added. It is useful for checking state from a front end or from test scripts."),
]
DEPLOY_STEPS = [
    "Open Remix at https://remix.ethereum.org and create a new file named StudentRecords.sol inside the contracts folder.",
    "Paste the source code shown on the previous page and open the Solidity Compiler panel. Select compiler version 0.8.20 or newer (0.8.26 was used during testing) and click Compile. The compiler should report no errors.",
    "Open the Deploy and Run Transactions panel. Set Environment to Remix VM (Cancun), select the StudentRecords contract and click Deploy.",
    "In the deployed contract panel, call addStudent with _id = 2212335, _name = \"Jibran Sarwar\", _age = 22 and _department = \"Computer Science\". Confirm the transaction.",
    "Call getStudent with _id = 2212335. The returned tuple is (2212335, \"Jibran Sarwar\", 22, \"Computer Science\").",
    "Call updateStudent with _id = 2212335, _name = \"Jibran Sarwar\", _age = 23 and _department = \"Software Engineering\". Confirm the transaction.",
    "Call getStudent with _id = 2212335 again. The returned tuple now is (2212335, \"Jibran Sarwar\", 23, \"Software Engineering\").",
    "To verify the existence guard, call getStudent or updateStudent with a missing id such as 9999. The call reverts with \"Student does not exist\". Calling addStudent again with id 2212335 reverts with \"Student already exists\".",
]
TEST_ROWS = [
    ("addStudent(2212335, \"Jibran Sarwar\", 22, \"Computer Science\")", "Transaction succeeds; StudentAdded event emitted."),
    ("getStudent(2212335)", "(2212335, \"Jibran Sarwar\", 22, \"Computer Science\")"),
    ("updateStudent(2212335, \"Jibran Sarwar\", 23, \"Software Engineering\")", "Transaction succeeds; StudentUpdated event emitted."),
    ("getStudent(2212335)", "(2212335, \"Jibran Sarwar\", 23, \"Software Engineering\")"),
    ("getStudent(9999)", "Reverts with \"Student does not exist\"."),
    ("addStudent(2212335, \"Jibran Sarwar\", 22, \"Computer Science\")", "Reverts with \"Student already exists\"."),
]

screenshots = sorted(
    p for p in glob.glob(os.path.join(WORK_DIR, "remix*.png")) + glob.glob(os.path.join(WORK_DIR, "remix*.jpg"))
    if "logo" not in os.path.basename(p).lower()
)


# ---------------------------------------------------------------------------
# Shared DOCX helpers
# ---------------------------------------------------------------------------
def set_cell_margins(cell, top=50, bottom=50, left=70, right=70):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement('w:tcMar')
    for m, val in [('top', top), ('bottom', bottom), ('left', left), ('right', right)]:
        node = OxmlElement(f'w:{m}')
        node.set(qn('w:w'), str(val))
        node.set(qn('w:type'), 'dxa')
        tcMar.append(node)
    tcPr.append(tcMar)


def set_cell_background(cell, hex_color):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tcPr.append(shd)


def set_col_widths(table, widths_in_inches):
    table.autofit = False
    tblGrid = table._tbl.tblGrid
    if tblGrid is not None:
        for idx, gridCol in enumerate(tblGrid.findall(qn('w:gridCol'))):
            if idx < len(widths_in_inches):
                gridCol.set(qn('w:w'), str(int(widths_in_inches[idx] * 1440)))
    for row in table.rows:
        for idx, width in enumerate(widths_in_inches):
            cell = row.cells[idx]
            cell.width = Inches(width)
            tcPr = cell._tc.get_or_add_tcPr()
            for old_tcW in tcPr.findall(qn('w:tcW')):
                tcPr.remove(old_tcW)
            tcW = OxmlElement('w:tcW')
            tcW.set(qn('w:w'), str(int(width * 1440)))
            tcW.set(qn('w:type'), 'dxa')
            tcPr.append(tcW)


def set_page_borders(section):
    sectPr = section._sectPr
    existing = sectPr.find(qn('w:pgBorders'))
    if existing is not None:
        sectPr.remove(existing)
    borders_xml = parse_xml(
        f'<w:pgBorders {nsdecls("w")} w:offsetFrom="page">\n'
        f'  <w:top w:val="single" w:sz="10" w:space="24" w:color="000000"/>\n'
        f'  <w:left w:val="single" w:sz="10" w:space="24" w:color="000000"/>\n'
        f'  <w:bottom w:val="single" w:sz="10" w:space="24" w:color="000000"/>\n'
        f'  <w:right w:val="single" w:sz="10" w:space="24" w:color="000000"/>\n'
        f'</w:pgBorders>'
    )
    sectPr.append(borders_xml)


def setup_footer(section):
    footer = section.footer
    p_ft = footer.paragraphs[0]
    p_ft.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_ft.paragraph_format.space_before = Pt(2)
    p_ft.paragraph_format.space_after = Pt(0)
    pPr = p_ft._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>\n'
        f'  <w:top w:val="single" w:sz="6" w:space="4" w:color="000000"/>\n'
        f'</w:pBdr>'
    )
    pPr.append(pBdr)
    p_ft.paragraph_format.tab_stops.add_tab_stop(Inches(4.3))
    p_ft.paragraph_format.tab_stops.add_tab_stop(Inches(5.9))
    parts = ["Intro to Blockchain Tech", "BSCS–8", "SZABIST-ISB"]
    for i, text in enumerate(parts):
        if i:
            p_ft.add_run("\t")
        r = p_ft.add_run(text)
        r.font.name = 'Arial'
        r.font.size = Pt(9.0)
        r.font.bold = True
        r.font.color.rgb = RGBColor(0, 0, 0)


def add_header_banner(doc, logo_path):
    tbl_top = doc.add_table(rows=1, cols=2)
    tbl_top.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_col_widths(tbl_top, [1.15, 5.75])
    c_logo = tbl_top.cell(0, 0)
    c_text = tbl_top.cell(0, 1)
    set_cell_margins(c_logo, top=0, bottom=0, left=0, right=10)
    set_cell_margins(c_text, top=10, bottom=10, left=10, right=0)

    p_l = c_logo.paragraphs[0]
    p_l.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_l.paragraph_format.space_before = Pt(0)
    p_l.paragraph_format.space_after = Pt(0)
    if os.path.exists(logo_path):
        p_l.add_run().add_picture(logo_path, width=Inches(1.0))

    p_t = c_text.paragraphs[0]
    p_t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_t.paragraph_format.space_before = Pt(22)
    p_t.paragraph_format.space_after = Pt(0)
    r_t = p_t.add_run("Shaheed Zulfikar Ali Bhutto Institute of Science & Technology")
    r_t.font.name = 'Arial'
    r_t.font.size = Pt(12.5)
    r_t.font.underline = True
    r_t.font.color.rgb = RGBColor(0, 0, 0)

    p_gap = doc.add_paragraph()
    p_gap.paragraph_format.space_before = Pt(2)
    p_gap.paragraph_format.space_after = Pt(2)

    tbl_dept = doc.add_table(rows=1, cols=1)
    tbl_dept.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_col_widths(tbl_dept, [6.9])
    c_dept = tbl_dept.cell(0, 0)
    set_cell_background(c_dept, "D9D9D9")
    set_cell_margins(c_dept, top=35, bottom=35, left=80, right=80)
    tcPr = c_dept._tc.get_or_add_tcPr()
    borders = parse_xml(
        f'<w:tcBorders {nsdecls("w")}>\n'
        f'  <w:top w:val="single" w:sz="8" w:space="0" w:color="000000"/>\n'
        f'  <w:left w:val="single" w:sz="8" w:space="0" w:color="000000"/>\n'
        f'  <w:bottom w:val="single" w:sz="8" w:space="0" w:color="000000"/>\n'
        f'  <w:right w:val="single" w:sz="8" w:space="0" w:color="000000"/>\n'
        f'</w:tcBorders>'
    )
    tcPr.append(borders)
    p_d = c_dept.paragraphs[0]
    p_d.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_d.paragraph_format.space_before = Pt(0)
    p_d.paragraph_format.space_after = Pt(0)
    r_d = p_d.add_run("COMPUTER SCIENCE DEPARTMENT")
    r_d.font.name = 'Times New Roman'
    r_d.font.size = Pt(11.5)
    r_d.font.bold = True
    r_d.font.color.rgb = RGBColor(0, 0, 0)


def add_body(doc, text, bold_prefix=None, space_after=4, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
             left_indent=None, font_size=11, space_before=0):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.15
    if left_indent is not None:
        p.paragraph_format.left_indent = Inches(left_indent)
    if bold_prefix:
        r_pre = p.add_run(bold_prefix)
        r_pre.font.name = 'Arial'
        r_pre.font.size = Pt(font_size)
        r_pre.font.bold = True
        r_pre.font.color.rgb = RGBColor(0, 0, 0)
    r = p.add_run(text)
    r.font.name = 'Arial'
    r.font.size = Pt(font_size)
    r.font.color.rgb = RGBColor(0, 0, 0)
    return p


def add_heading(doc, text, size=12, space_before=10, space_after=4):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.font.name = 'Arial'
    r.font.size = Pt(size)
    r.font.bold = True
    r.font.color.rgb = RGBColor(0, 0, 0)
    return p


def set_table_borders(table):
    tbl = table._tbl
    tblPr = tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>\n'
        f'  <w:top w:val="single" w:sz="8" w:space="0" w:color="333333"/>\n'
        f'  <w:left w:val="single" w:sz="4" w:space="0" w:color="333333"/>\n'
        f'  <w:bottom w:val="single" w:sz="8" w:space="0" w:color="333333"/>\n'
        f'  <w:right w:val="single" w:sz="4" w:space="0" w:color="333333"/>\n'
        f'  <w:insideH w:val="single" w:sz="4" w:space="0" w:color="B0B0B0"/>\n'
        f'  <w:insideV w:val="single" w:sz="4" w:space="0" w:color="B0B0B0"/>\n'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def add_test_table(doc):
    cap = doc.add_paragraph()
    cap.paragraph_format.space_before = Pt(8)
    cap.paragraph_format.space_after = Pt(4)
    cap.paragraph_format.keep_with_next = True
    r1 = cap.add_run("Table 1: ")
    r1.font.name = 'Arial'; r1.font.size = Pt(10); r1.font.bold = True; r1.font.color.rgb = RGBColor(0, 0, 0)
    r2 = cap.add_run("Test calls executed against the deployed StudentRecords contract.")
    r2.font.name = 'Arial'; r2.font.size = Pt(10); r2.font.italic = True; r2.font.color.rgb = RGBColor(0, 0, 0)

    table = doc.add_table(rows=1 + len(TEST_ROWS), cols=3)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_col_widths(table, [2.55, 2.65, 1.7])
    set_table_borders(table)
    headers = ["Call", "Input", "Observed Result"]
    for idx, h in enumerate(headers):
        cell = table.rows[0].cells[idx]
        set_cell_background(cell, "EAEAEA")
        set_cell_margins(cell)
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h)
        r.font.name = 'Arial'; r.font.size = Pt(9.5); r.font.bold = True; r.font.color.rgb = RGBColor(0, 0, 0)
    # repeat header row and prevent row splitting
    trPr = table.rows[0]._tr.get_or_add_trPr()
    trPr.append(OxmlElement('w:tblHeader'))
    for i, (call, result) in enumerate(TEST_ROWS, start=1):
        values = [call, result, result]
        # derive cleaner split: call label / input / result
        if call.startswith("addStudent("):
            label, arg = "addStudent", call[len("addStudent"):].strip("()")
        elif call.startswith("updateStudent("):
            label, arg = "updateStudent", call[len("updateStudent"):].strip("()")
        elif call.startswith("getStudent("):
            label, arg = "getStudent", call[len("getStudent"):].strip("()")
        else:
            label, arg = call, ""
        values = [label, arg, result]
        for idx, val in enumerate(values):
            cell = table.rows[i].cells[idx]
            set_cell_margins(cell)
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.0
            r = p.add_run(val)
            r.font.name = 'Arial'; r.font.size = Pt(9.0); r.font.color.rgb = RGBColor(0, 0, 0)
        trPr = table.rows[i]._tr.get_or_add_trPr()
        trPr.append(OxmlElement('w:cantSplit'))


def build_docx():
    doc = Document()
    normal = doc.styles['Normal']
    normal.font.name = 'Arial'
    normal.font.size = Pt(11)
    normal.font.color.rgb = RGBColor(0, 0, 0)

    section = doc.sections[0]
    section.top_margin = Inches(0.75)
    section.bottom_margin = Inches(0.75)
    section.left_margin = Inches(0.8)
    section.right_margin = Inches(0.8)
    set_page_borders(section)
    setup_footer(section)

    # ---------------- PAGE 1: COVER PAGE ----------------
    add_header_banner(doc, LOGO_PATH)

    p_tm = doc.add_paragraph()
    p_tm.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_tm.paragraph_format.space_before = Pt(18)
    p_tm.paragraph_format.space_after = Pt(12)
    p_tm.paragraph_format.right_indent = Inches(0.25)
    for txt, ul in [("Total Marks: ", False), ("____03____", True)]:
        r = p_tm.add_run(txt)
        r.font.name = 'Arial'; r.font.size = Pt(12.5); r.font.bold = True; r.font.underline = ul; r.font.color.rgb = RGBColor(0, 0, 0)

    p_om = doc.add_paragraph()
    p_om.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_om.paragraph_format.space_before = Pt(0)
    p_om.paragraph_format.space_after = Pt(26)
    p_om.paragraph_format.right_indent = Inches(0.2)
    for txt, ul in [("Obtained Marks: ", False), ("___________", False)]:
        r = p_om.add_run(txt)
        r.font.name = 'Arial'; r.font.size = Pt(12.5); r.font.bold = True; r.font.underline = ul; r.font.color.rgb = RGBColor(0, 0, 0)

    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(22)
    p_title.paragraph_format.space_after = Pt(22)
    p_title.paragraph_format.line_spacing = 1.0
    r = p_title.add_run("Introduction to Blockchain\nTechnology")
    r.font.name = 'Arial'; r.font.size = Pt(25); r.font.bold = True; r.font.color.rgb = RGBColor(0, 0, 0)

    p_sub = doc.add_paragraph()
    p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_sub.paragraph_format.space_before = Pt(4)
    p_sub.paragraph_format.space_after = Pt(24)
    p_sub.paragraph_format.line_spacing = 1.05
    r = p_sub.add_run("Assignment#4\nSection-B")
    r.font.name = 'Arial'; r.font.size = Pt(18); r.font.bold = True; r.font.underline = True; r.font.color.rgb = RGBColor(0, 0, 0)

    p_due = doc.add_paragraph()
    p_due.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_due.paragraph_format.space_before = Pt(4)
    p_due.paragraph_format.space_after = Pt(88)
    r = p_due.add_run("LastdateofSubmission: " + DUE_DATE)
    r.font.name = 'Arial'; r.font.size = Pt(11); r.font.bold = True; r.font.underline = True; r.font.color.rgb = RGBColor(0, 0, 0)

    tbl_creds = doc.add_table(rows=3, cols=2)
    tbl_creds.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_col_widths(tbl_creds, [1.5, 5.2])
    creds_data = [("Submitted To:", INSTRUCTOR), ("Student Name:", STUDENT_NAME), ("Reg Number:", STUDENT_ID)]
    for idx, (label, val) in enumerate(creds_data):
        row = tbl_creds.rows[idx]
        c_lbl = row.cells[0]
        c_val = row.cells[1]
        set_cell_margins(c_lbl, top=120, bottom=35, left=20, right=10)
        set_cell_margins(c_val, top=120, bottom=35, left=30, right=20)
        tcPr_val = c_val._tc.get_or_add_tcPr()
        bdr_val = parse_xml(
            f'<w:tcBorders {nsdecls("w")}>\n'
            f'  <w:bottom w:val="single" w:sz="6" w:space="0" w:color="000000"/>\n'
            f'</w:tcBorders>'
        )
        tcPr_val.append(bdr_val)
        for cell, text, size in [(c_lbl, label, 12.5), (c_val, val, 12.5)]:
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(3)
            p.paragraph_format.space_after = Pt(1)
            r = p.add_run(text)
            r.font.name = 'Arial'; r.font.size = Pt(size); r.font.bold = True; r.font.color.rgb = RGBColor(0, 0, 0)

    doc.add_page_break()

    # ---------------- PAGE 2: QUESTION + DESIGN ----------------
    add_header_banner(doc, LOGO_PATH)

    p_q = doc.add_paragraph()
    p_q.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_q.paragraph_format.space_before = Pt(10)
    p_q.paragraph_format.space_after = Pt(3)
    p_q.paragraph_format.line_spacing = 1.12
    r = p_q.add_run("Q: ")
    r.font.name = 'Arial'; r.font.size = Pt(11); r.font.bold = True; r.font.color.rgb = RGBColor(0, 0, 0)
    r = p_q.add_run(QUESTION_LINES[1][0])
    r.font.name = 'Arial'; r.font.size = Pt(11); r.font.color.rgb = RGBColor(0, 0, 0)
    r = p_q.add_run(" (CLO-3)")
    r.font.name = 'Arial'; r.font.size = Pt(10); r.font.bold = True; r.font.color.rgb = RGBColor(0, 0, 0)

    add_heading(doc, "Task:", size=11, space_before=4, space_after=2)
    for num, txt in TASK_ITEMS:
        add_body(doc, txt, bold_prefix=num, space_after=2, left_indent=0.25)
    add_body(doc, "Requirements:", space_after=2, space_before=3, bold_prefix="")
    for item in REQ_ITEMS:
        add_body(doc, "• " + item, space_after=2, left_indent=0.35)
    add_body(doc, "Assignment Instructions:", space_after=2, space_before=3, bold_prefix="")
    for item in INSTRUCTION_ITEMS:
        add_body(doc, "• " + item, space_after=2, left_indent=0.35)

    add_heading(doc, "Answer:", size=12, space_before=10, space_after=4)
    add_body(doc, ANSWER_INTRO, space_after=4)
    add_heading(doc, "Contract Design", size=11, space_before=6, space_after=3)
    for prefix, text in DESIGN_POINTS:
        add_body(doc, text, bold_prefix=prefix, space_after=3, left_indent=0.15)

    doc.add_page_break()

    # ---------------- PAGE 3: SOLIDITY CODE ----------------
    add_heading(doc, "Solidity Source Code (StudentRecords.sol)", size=11.5, space_before=0, space_after=4)
    for line in SOL_CODE.split("\n"):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.0
        p.paragraph_format.left_indent = Inches(0.08)
        r = p.add_run(line if line else " ")
        r.font.name = 'Consolas'
        r.font.size = Pt(8.5)
        r.font.color.rgb = RGBColor(0, 0, 0)

    doc.add_page_break()

    # ---------------- PAGE 4: DEPLOYMENT + TESTING ----------------
    add_header_banner(doc, LOGO_PATH)
    add_heading(doc, "Compilation and Testing in Remix", size=12, space_before=10, space_after=4)
    for idx, step in enumerate(DEPLOY_STEPS, start=1):
        add_body(doc, step, bold_prefix=f"{idx}. ", space_after=3, left_indent=0.15, font_size=10.5)

    add_heading(doc, "Observed Output", size=11, space_before=8, space_after=2)
    add_body(
        doc,
        "The following calls were executed after deploying the contract. The first getStudent call confirms the inserted record, and the second confirms that updateStudent replaced the age and department while keeping the same id.",
        space_after=2,
        font_size=10.5,
    )
    add_test_table(doc)
    add_body(doc, f"GitHub Repository: {REPO_URL}", space_before=5, space_after=2, font_size=9.5)

    if screenshots:
        doc.add_page_break()
        add_heading(doc, "Remix Working Screenshots", size=11, space_before=0, space_after=4)
        for idx, shot in enumerate(screenshots[:4], start=1):
            p_img = doc.add_paragraph()
            p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_img.paragraph_format.space_before = Pt(2)
            p_img.paragraph_format.space_after = Pt(3)
            p_img.add_run().add_picture(shot, width=Inches(6.3))
            cap = doc.add_paragraph()
            cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
            cap.paragraph_format.space_before = Pt(0)
            cap.paragraph_format.space_after = Pt(6)
            rr = cap.add_run(f"Figure {idx}: StudentRecords contract running in Remix after adding, updating and retrieving the student record.")
            rr.font.name = 'Arial'; rr.font.size = Pt(9.5); rr.font.italic = True; rr.font.color.rgb = RGBColor(0, 0, 0)

    doc.save(DOCX_PATH)
    print("Saved DOCX:", DOCX_PATH)


# ---------------------------------------------------------------------------
# HTML -> PDF version
# ---------------------------------------------------------------------------
def esc(text):
    return html.escape(text)


def build_html():
    with open(LOGO_PATH, "rb") as fh:
        logo_b64 = base64.b64encode(fh.read()).decode("ascii")
    logo_uri = "data:image/png;base64," + logo_b64

    header_html = f'''
      <div class="top-banner">
        <img class="logo" src="{logo_uri}" />
        <div class="inst-line">Shaheed Zulfikar Ali Bhutto Institute of Science &amp; Technology</div>
      </div>
      <div class="dept-bar">COMPUTER SCIENCE DEPARTMENT</div>
    '''
    footer_html = '''
      <div class="footer">
        <div class="footer-line"></div>
        <div class="footer-row"><span>Intro to Blockchain Tech</span><span>BSCS–8</span><span>SZABIST-ISB</span></div>
      </div>
    '''

    task_html = "".join(f'<p class="body ind"><span class="bold">{esc(n)}</span>{esc(t)}</p>' for n, t in TASK_ITEMS)
    req_html = "".join(f'<p class="body ind2">&#8226; {esc(x)}</p>' for x in REQ_ITEMS)
    instr_html = "".join(f'<p class="body ind2">&#8226; {esc(x)}</p>' for x in INSTRUCTION_ITEMS)
    design_html = "".join(f'<p class="body ind"><span class="bold">{esc(p)}</span>{esc(t)}</p>' for p, t in DESIGN_POINTS)
    steps_html = "".join(f'<p class="body ind small"><span class="bold">{i}. </span>{esc(s)}</p>' for i, s in enumerate(DEPLOY_STEPS, start=1))
    code_html = "".join(f'<div class="code-line">{esc(line) if line.strip() else "&nbsp;"}</div>' for line in SOL_CODE.split("\n"))

    rows_html = ""
    for call, result in TEST_ROWS:
        if call.startswith("addStudent("):
            label, arg = "addStudent", call[len("addStudent"):].strip("()")
        elif call.startswith("updateStudent("):
            label, arg = "updateStudent", call[len("updateStudent"):].strip("()")
        elif call.startswith("getStudent("):
            label, arg = "getStudent", call[len("getStudent"):].strip("()")
        else:
            label, arg = call, ""
        rows_html += f'<tr><td>{esc(label)}</td><td>{esc(arg)}</td><td>{esc(result)}</td></tr>'

    screenshots_html = ""
    screenshot_uris = []
    for idx, shot in enumerate(screenshots[:4], start=1):
        mime = "jpeg" if shot.lower().endswith(".jpg") else "png"
        with open(shot, "rb") as fh:
            shot_uri = f"data:image/{mime};base64," + base64.b64encode(fh.read()).decode("ascii")
        screenshot_uris.append((idx, shot_uri))
    for group_start in range(0, len(screenshot_uris), 2):
        group = screenshot_uris[group_start:group_start + 2]
        screenshots_html += f'''
   <div class="sheet screenshot-sheet">
     <div class="frame"></div>
     <div class="content screenshot-content">
       {''.join(f'<div class="screenshot-item"><div class="heading small">Remix Working Screenshot {idx}</div><img src="{shot_uri}" /><div class="caption">Figure {idx}: Authentic Remix state for the StudentRecords contract.</div></div>' for idx, shot_uri in group)}
     </div>
     {footer_html}
   </div>'''

    # Page 4 or 5 can grow; let Chromium paginate body after code page.
    doc_html = f'''<!doctype html>
<html><head><meta charset="utf-8"><title>Assignment 04 - Blockchain Technology</title>
<style>
  @page {{ size: letter; margin: 0; }}
  * {{ box-sizing: border-box; }}
  body {{ margin: 0; padding: 0; font-family: Arial, "Liberation Sans", sans-serif; color: #000; }}
  .sheet {{ width: 8.5in; height: 11in; position: relative; overflow: hidden; page-break-after: always; }}
  .sheet:last-child {{ page-break-after: auto; }}
  .frame {{ position: absolute; top: .45in; left: .45in; right: .45in; bottom: .45in; border: 1.5px solid #000; }}
  .content {{ position: absolute; top: .68in; left: .72in; right: .72in; bottom: .68in; overflow: hidden; }}
  .footer {{ position: absolute; left: .72in; right: .72in; bottom: .55in; }}
  .footer-line {{ border-top: 1px solid #000; margin-bottom: 3px; }}
  .footer-row {{ display: flex; justify-content: space-between; font-size: 9pt; font-weight: bold; padding: 0 0.15in; }}
  .top-banner {{ display: flex; align-items: flex-start; }}
  .logo {{ width: 1in; height: auto; }}
  .inst-line {{ flex: 1; text-align: center; text-decoration: underline; font-size: 12.5pt; padding-top: .26in; }}
  .dept-bar {{ background: #D9D9D9; border: 1.5px solid #000; text-align: center; font-family: "Times New Roman", "Liberation Serif", serif; font-weight: bold; font-size: 11.5pt; padding: 2px 0; margin-top: 4px; }}
  .cover-inner {{ padding: 0 0.12in; }}
  .marks {{ text-align: right; padding-right: .12in; margin-top: 16pt; font-weight: bold; font-size: 12.5pt; line-height: 1.7; }}
  .marks .under {{ text-decoration: underline; }}
  .cover-title {{ text-align: center; font-weight: bold; font-size: 25pt; line-height: 1.15; margin-top: 36pt; }}
  .cover-sub {{ text-align: center; font-weight: bold; text-decoration: underline; font-size: 18pt; line-height: 1.25; margin-top: 24pt; }}
  .cover-due {{ text-align: center; font-weight: bold; text-decoration: underline; font-size: 11pt; margin-top: 22pt; }}
  .creds {{ margin-top: 1.15in; padding: 0 .15in; }}
  .cred-row {{ display: flex; align-items: flex-end; margin-bottom: .16in; }}
  .cred-label {{ width: 1.45in; font-weight: bold; font-size: 12.5pt; }}
  .cred-val {{ flex: 1; font-weight: bold; font-size: 12.5pt; border-bottom: 1px solid #000; padding-bottom: 2px; }}
  .body {{ font-size: 11pt; line-height: 1.15; text-align: justify; margin: 3pt 0; }}
  .body.small {{ font-size: 10.5pt; }}
  .ind {{ margin-left: .22in; }}
  .ind2 {{ margin-left: .38in; }}
  .bold {{ font-weight: bold; }}
  .heading {{ font-size: 12pt; font-weight: bold; margin: 9pt 0 4pt 0; }}
  .heading.small {{ font-size: 11pt; margin: 7pt 0 3pt 0; }}
  .code-page {{ top: .60in; left: .72in; right: .72in; bottom: .65in; }}
  .code-line {{ font-family: Consolas, "Liberation Mono", monospace; font-size: 8.4pt; line-height: 1.20; white-space: pre; }}
  table.test {{ width: 100%; border-collapse: collapse; margin-top: 4pt; font-size: 8.8pt; }}
  table.test th, table.test td {{ border: 1px solid #B0B0B0; padding: 3px 5px; vertical-align: top; text-align: left; }}
  table.test th {{ background: #EAEAEA; font-weight: bold; border-top: 1.5px solid #333; border-bottom: 1.5px solid #333; }}
  table.test tr:last-child td {{ border-bottom: 1.5px solid #333; }}
  .caption {{ font-size: 10pt; font-style: italic; margin: 2pt 0 7pt 0; }}
  .caption .tbl {{ font-style: normal; font-weight: bold; }}
  .figure {{ text-align: center; margin-top: 8pt; }}
  .figure img {{ max-width: 100%; max-height: 3.1in; border: 0; }}
  .screenshot-content {{ text-align: center; }}
  .screenshot-item {{ margin-bottom: 12pt; }}
  .screenshot-content img {{ max-width: 100%; max-height: 3.65in; object-fit: contain; }}
  .screenshot-sheet .caption {{ text-align: center; }}
  .screenshot-content {{ text-align: center; }}
  .screenshot-content img {{ max-width: 100%; max-height: 8.35in; object-fit: contain; }}
  .screenshot-sheet .caption {{ text-align: center; }}
</style></head>
<body>
  <!-- Cover page -->
  <div class="sheet">
    <div class="frame"></div>
    <div class="content cover-inner">
      {header_html}
      <div class="marks">
        <div>Total Marks: <span class="under">&nbsp;&nbsp;&nbsp;&nbsp;03&nbsp;&nbsp;&nbsp;&nbsp;</span></div>
        <div>Obtained Marks: <span class="under">&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;</span></div>
      </div>
      <div class="cover-title">Introduction to Blockchain<br/>Technology</div>
      <div class="cover-sub">Assignment#4<br/>Section-B</div>
      <div class="cover-due">LastdateofSubmission: {esc(DUE_DATE)}</div>
      <div class="creds">
        <div class="cred-row"><div class="cred-label">Submitted To:</div><div class="cred-val">{esc(INSTRUCTOR)}</div></div>
        <div class="cred-row"><div class="cred-label">Student Name:</div><div class="cred-val">{esc(STUDENT_NAME)}</div></div>
        <div class="cred-row"><div class="cred-label">Reg Number:</div><div class="cred-val">{esc(STUDENT_ID)}</div></div>
      </div>
    </div>
    {footer_html}
  </div>

  <!-- Question and design -->
  <div class="sheet">
    <div class="frame"></div>
    <div class="content">
      {header_html}
      <p class="body" style="margin-top:10pt;"><span class="bold">Q: </span>{esc(QUESTION_LINES[1][0])} <span class="bold" style="font-size:10pt;">(CLO-3)</span></p>
      <div class="heading small">Task:</div>
      {task_html}
      <p class="body ind"><span class="bold">Requirements:</span></p>
      {req_html}
      <p class="body ind"><span class="bold">Assignment Instructions:</span></p>
      {instr_html}
      <div class="heading">Answer:</div>
      <p class="body">{esc(ANSWER_INTRO)}</p>
      <div class="heading small">Contract Design</div>
      {design_html}
    </div>
    {footer_html}
  </div>

  <!-- Code page -->
  <div class="sheet">
    <div class="frame"></div>
    <div class="content code-page">
      <div class="heading small" style="margin-top:0;">Solidity Source Code (StudentRecords.sol)</div>
      {code_html}
    </div>
    {footer_html}
  </div>

  <!-- Deployment/testing page -->
   <div class="sheet">
     <div class="frame"></div>
     <div class="content" style="position:relative; top:0; left:0; right:0; bottom:auto; margin:.68in .72in .68in .72in; height:9.65in;">
      {header_html}
      <div class="heading" style="margin-top:10pt;">Compilation and Testing in Remix</div>
      {steps_html}
      <div class="heading small">Observed Output</div>
      <p class="body small">The following calls were executed after deploying the contract. The first getStudent call confirms the inserted record, and the second confirms that updateStudent replaced the age and department while keeping the same id.</p>
      <div class="caption"><span class="tbl">Table 1:</span> Test calls executed against the deployed StudentRecords contract.</div>
       <table class="test">
         <thead><tr><th style="width:24%;">Call</th><th style="width:38%;">Input</th><th style="width:38%;">Observed Result</th></tr></thead>
         <tbody>{rows_html}</tbody>
       </table>
       <p class="body small" style="margin-top:6pt;">GitHub Repository: <a href="{REPO_URL}">{REPO_URL}</a></p>
     </div>
     {footer_html}
   </div>
   {screenshots_html}
</body></html>'''

    os.makedirs(os.path.dirname(HTML_PATH), exist_ok=True)
    with open(HTML_PATH, "w", encoding="utf-8") as fh:
        fh.write(doc_html)
    print("Wrote HTML:", HTML_PATH)


def build_pdf():
    subprocess.run([
        CHROME, "--headless=new", "--no-sandbox", "--disable-gpu",
        "--no-pdf-header-footer", f"--print-to-pdf={PDF_PATH}",
        "file://" + HTML_PATH
    ], check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    print("Saved PDF:", PDF_PATH)


if __name__ == "__main__":
    build_docx()
    build_html()
    build_pdf()
