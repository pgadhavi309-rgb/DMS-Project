import sys
import os

print("--- Script Start Ho Gaya Hai ---")

try:
    from docx import Document
    from docx.shared import Inches, Pt, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
    from docx.oxml.ns import qn
    print("SUCCESS: 'python-docx' library mil gayi hai.")
except ImportError:
    print("ERROR: 'python-docx' library installed nahi hai.")
    print("Please run command: pip install python-docx")
    sys.exit()

# --- Helper Functions ---
def set_font(run, font_name='Times New Roman', size=12, bold=False, italic=False, color=None):
    run.font.name = font_name
    run._element.rPr.rFonts.set(qn('w:eastAsia'), font_name)
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    if color:
        run.font.color.rgb = color

def add_heading(doc, text, level=1):
    doc.add_paragraph("\n")
    heading = doc.add_heading(text, level=level)
    run = heading.runs[0]
    set_font(run, size=16 if level==1 else 14, bold=True, color=RGBColor(0, 0, 0))
    heading.alignment = WD_ALIGN_PARAGRAPH.LEFT

def add_para(doc, text, bold=False, italic=False):
    p = doc.add_paragraph()
    run = p.add_run(text)
    set_font(run, bold=bold, italic=italic)
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.space_after = Pt(10)
    return p

def add_placeholder_box(doc, label, height_lines=10):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(f"\n[ INSERT {label} HERE ]\n")
    set_font(run, bold=True, color=RGBColor(255, 0, 0))
    
    table = doc.add_table(rows=1, cols=1)
    table.style = 'Table Grid'
    cell = table.cell(0, 0)
    cell_p = cell.paragraphs[0]
    cell_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cell_run = cell_p.add_run(f"\n\n(Space reserved for {label})\n\n" + "\n"*height_lines)
    set_font(cell_run, size=10, italic=True, color=RGBColor(100, 100, 100))
    doc.add_paragraph("\n")

def page_break(doc):
    doc.add_page_break()

# --- Main Report Generation ---
def create_smartdms_report():
    print("Document create karna shuru kar raha hu...")
    doc = Document()
    
    # Page Setup
    section = doc.sections[0]
    section.page_height = Inches(11.69)
    section.page_width = Inches(8.27)
    section.left_margin = Inches(1.0)
    section.right_margin = Inches(1.0)

    # ==========================
    # 1. TITLE PAGE
    # ==========================
    for _ in range(3): doc.add_paragraph()
    p = doc.add_paragraph("A PROJECT REPORT ON")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_font(p.runs[0], size=14, bold=True)
    
    p = doc.add_paragraph("SmartDMS\n(Smart Python-Powered Documents Management System)")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_font(p.runs[0], size=24, bold=True)

    doc.add_paragraph("\n")
    p = doc.add_paragraph("Submitted in partial fulfillment of the requirements for the degree of\nBachelor of Computer Applications (BCA)")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_font(p.runs[0], size=14)
    
    doc.add_paragraph("\n\n")
    p = doc.add_paragraph("Submitted By Team:")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_font(p.runs[0], size=14, bold=True)
    
    p = doc.add_paragraph("1. Pragnesh Raval (Backend)\n2. Parth Gadhavi (Implementation)\n3. Yash Raval (Frontend)")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_font(p.runs[0], size=14)
    
    doc.add_paragraph("\n\n")
    p = doc.add_paragraph("College: College of Computer Management Studies, Vadu\nInternship: BISAG-N")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_font(p.runs[0], size=16, bold=True)
    
    p = doc.add_paragraph("\n2025-2026")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    page_break(doc)

    print("Title page ban gaya...")

    # ==========================
    # PRELIMINARY PAGES
    # ==========================
    add_heading(doc, "CERTIFICATE (COLLEGE)")
    add_placeholder_box(doc, "COLLEGE CERTIFICATE IMAGE", height_lines=15)
    page_break(doc)
    
    add_heading(doc, "CERTIFICATE (BISAG-N)")
    add_placeholder_box(doc, "INTERNSHIP CERTIFICATE IMAGE", height_lines=15)
    page_break(doc)
    
    add_heading(doc, "ACKNOWLEDGEMENT")
    add_para(doc, "We express our gratitude to our guides at College of Computer Management Studies, Vadu and BISAG-N for their support during the development of SmartDMS.")
    page_break(doc)

    lists = ["List of Figures", "List of Tables", "List of Abbreviations", "List of Definitions", "List of Screenshots"]
    for l in lists:
        add_heading(doc, l)
        add_placeholder_box(doc, f"{l} Content", height_lines=5)
        page_break(doc)

    add_heading(doc, "TABLE OF CONTENTS")
    add_para(doc, "(Please generate the automatic Table of Contents here using Word: References > Table of Contents)")
    page_break(doc)

    # ==========================
    # CHAPTERS
    # ==========================
    print("Chapters add kar raha hu...")
    
    # CH 1
    add_heading(doc, "1. Introduction")
    add_heading(doc, "1.1 Project Details", level=2)
    add_para(doc, "SmartDMS is a secure, web-based application designed to manage, store, and track electronic documents. Built using Python (Flask) and MySQL.")
    add_heading(doc, "1.2 Purpose", level=2)
    add_para(doc, "The main purpose is to replace manual file keeping with a digital, encrypted vault.")
    add_heading(doc, "1.3 Scope", level=2)
    add_para(doc, "Includes Admin Panel, User Dashboard, Encryption Module, and Audit Logs.")
    add_heading(doc, "1.4 Objectives", level=2)
    add_para(doc, "1. Secure Data. 2. Role-based Access. 3. Remote Access.")
    add_heading(doc, "1.5 Technology Stack Used", level=2)
    add_placeholder_box(doc, "Technology Stack Diagram")
    add_heading(doc, "1.6 Literature Review", level=2)
    add_para(doc, "Comparison with existing cloud systems and local storage methods.")
    page_break(doc)

    # CH 2
    add_heading(doc, "2. Project Management")
    add_heading(doc, "2.1 Feasibility Study", level=2)
    add_para(doc, "Analysing Technical, Operational, and Economic feasibility.")
    add_heading(doc, "2.2 Project Planning", level=2)
    add_para(doc, "Using Agile Methodology for development.")
    add_heading(doc, "2.3 Project Scheduling", level=2)
    add_placeholder_box(doc, "GANTT CHART / TIMELINE", height_lines=12)
    page_break(doc)

    # CH 3
    add_heading(doc, "3. System Requirement Study")
    add_heading(doc, "3.4 Functional Requirements", level=2)
    add_para(doc, "Login, Upload, Delete, Share, Admin Approval.")
    add_heading(doc, "3.6 Hardware & Software Requirements", level=2)
    add_para(doc, "Python 3.10+, MySQL 8.0, 8GB RAM Server.")
    add_heading(doc, "3.7 Constraints", level=2)
    add_para(doc, "Security constraints and UI adaptability.")
    page_break(doc)

    # CH 4
    add_heading(doc, "4. Proposed System Requirements")
    add_heading(doc, "4.1 Overview", level=2)
    add_para(doc, "A centralized system with Dark Glassmorphism UI.")
    add_heading(doc, "4.3 System Features", level=2)
    add_para(doc, "Real-time notifications, encrypted storage, drag-and-drop.")
    page_break(doc)

    # CH 5 - DESIGN (Important for pages)
    add_heading(doc, "5. System Design")
    add_heading(doc, "5.1 System Architecture", level=2)
    add_placeholder_box(doc, "MVC ARCHITECTURE DIAGRAM", height_lines=15)
    
    add_heading(doc, "5.2 UML Diagrams", level=2)
    diagrams = ["E-R Diagram", "Use Case Diagram", "Class Diagram", "Sequence Diagram", "Activity Diagram", "DFD Diagram", "Deployment Diagram"]
    for diag in diagrams:
        add_heading(doc, f"5.2.x {diag}", level=3)
        add_placeholder_box(doc, diag.upper(), height_lines=12)
        page_break(doc)

    add_heading(doc, "5.3 Database Design", level=2)
    add_placeholder_box(doc, "DATABASE TABLES / SCHEMA", height_lines=10)
    
    add_heading(doc, "5.5 Screenshots", level=2)
    screens = ["Login Page", "Dashboard", "File Upload", "Admin Panel", "Profile Page"]
    for s in screens:
        add_placeholder_box(doc, f"SCREENSHOT: {s}", height_lines=15)
        page_break(doc)

    # CH 6 - CODE (Page Filler)
    add_heading(doc, "6. Implementation Planning")
    add_heading(doc, "6.3 Coding Standards", level=2)
    add_para(doc, "Followed PEP-8 Standards.")
    
    add_heading(doc, "Source Code Snippets", level=2)
    add_para(doc, "(Paste your app.py, models.py, and routes here to fill pages)")
    add_placeholder_box(doc, "PASTE FULL CODE HERE (APP.PY)", height_lines=30)
    page_break(doc)

    # CH 7 - TESTING
    add_heading(doc, "7. Testing")
    add_heading(doc, "7.1 Testing Plan", level=2)
    add_para(doc, "Unit Testing and Integration Testing performed.")
    add_heading(doc, "7.3.1 Defect Logging", level=3)
    add_placeholder_box(doc, "TEST CASES TABLE", height_lines=15)
    page_break(doc)

    # CH 8, 9, 10
    add_heading(doc, "8. Limitations & Future Scope")
    add_para(doc, "Limitations: Internet dependency.\nFuture: AI Integration.")
    add_heading(doc, "9. Conclusion")
    add_para(doc, "Project completed successfully.")
    add_heading(doc, "10. Appendices")
    add_para(doc, "User Manual & Installation Guide.")
    
    # Save file
    file_name = "SmartDMS_Final_Report_Ready.docx"
    doc.save(file_name)
    print(f"\nSUCCESS! File '{file_name}' ban gayi hai!")
    print(f"Location: {os.getcwd()}")

if __name__ == "_main_":
    create_smartdms_report()