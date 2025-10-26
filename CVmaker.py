import json
import os
import subprocess
import platform
from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

# === LOAD DATA FROM JSON FILE ===
with open("resume_data.json", "r", encoding="utf-8") as f:
    data = json.load(f)

# Extract variables
name = data["name"]
contact_info = data["contact_info"]
title = data["title"]
subtitle = data["subtitle"]
summary = data["summary"]
skills = data["skills"]
experiences = data["experiences"]
education = data["education"]
output_path = data["output_path"]

# === Helper functions ===
def set_run_style(run, bold=False, size=11, color=None):
    run.font.name = 'Cambria'
    run._element.rPr.rFonts.set(qn('w:eastAsia'), 'Cambria')
    run.font.size = Pt(size)
    run.bold = bold
    if color:
        run.font.color.rgb = color

def add_heading(doc, text, size=14):
    p = doc.add_paragraph()
    run = p.add_run(text)
    set_run_style(run, bold=True, size=size)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    return p

def add_section_title(doc, title):
    p = doc.add_paragraph()
    run = p.add_run(title)
    set_run_style(run, bold=True, size=14, color=RGBColor(68, 114, 196))  # Blue title
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    add_horizontal_line(p)
    return p

def add_bullet_point(doc, text):
    p = doc.add_paragraph(text, style='List Bullet')
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    return p

def add_line_spacing(paragraph, before=0, after=6):
    paragraph.paragraph_format.space_before = Pt(before)
    paragraph.paragraph_format.space_after = Pt(after)

def add_horizontal_line(paragraph):
    """Adds a horizontal line (bottom border) under a paragraph."""
    p = paragraph._element
    pPr = p.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    bottom = OxmlElement('w:bottom')
    bottom.set(qn('w:val'), 'single')
    bottom.set(qn('w:sz'), '6')
    bottom.set(qn('w:space'), '1')
    bottom.set(qn('w:color'), '000000')
    pBdr.append(bottom)
    pPr.append(pBdr)

# === CREATE DOCUMENT ===
doc = Document()

# === HEADER ===
header = add_heading(doc, name, size=30)
add_horizontal_line(header)

p = doc.add_paragraph(contact_info)
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
add_line_spacing(p, after=10)

# === TITLE ===
p = doc.add_paragraph()
run = p.add_run(title)
set_run_style(run, bold=True, size=14, color=RGBColor(68, 114, 196))
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
add_horizontal_line(p)

p = doc.add_paragraph()
run = p.add_run(subtitle)
set_run_style(run, bold=True, size=12, color=RGBColor(0, 0, 0))
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
add_line_spacing(p, after=12)

# === SUMMARY ===
doc.add_paragraph(summary)
add_line_spacing(doc.paragraphs[-1], after=10)

# === PROFESSIONAL SKILLS ===
add_section_title(doc, "PROFESSIONAL SKILLS")
for s in skills:
    if ":" in s:
        before, after = s.split(":", 1)
        p = doc.add_paragraph(style='List Bullet')
        run1 = p.add_run(before + ":")
        set_run_style(run1, bold=True)
        run2 = p.add_run(after)
        set_run_style(run2)
        p.paragraph_format.space_after = Pt(2)
    else:
        add_bullet_point(doc, s)
add_line_spacing(doc.paragraphs[-1], after=10)

# === WORK EXPERIENCE ===
add_section_title(doc, "WORK EXPERIENCE")
for exp in experiences:
    if "–" in exp["company"]:
        company, location = exp["company"].split("–", 1)
    else:
        company, location = exp["company"], ""

    p = doc.add_paragraph()
    run_company = p.add_run(company.strip() + " – ")
    set_run_style(run_company, bold=True)
    run_location = p.add_run(location.strip())
    set_run_style(run_location)
    run_location.font.italic = True
    run_date = p.add_run("\t" + exp["date"])
    set_run_style(run_date)
    p.paragraph_format.tab_stops.add_tab_stop(Pt(432), alignment=WD_TAB_ALIGNMENT.RIGHT)
    p.paragraph_format.space_after = Pt(0)

    p2 = doc.add_paragraph()
    run_title = p2.add_run(exp["title"])
    set_run_style(run_title, bold=True, size=11)
    p2.paragraph_format.space_before = Pt(0)
    p2.paragraph_format.space_after = Pt(2)

    for b in exp["bullets"]:
        add_bullet_point(doc, b)
add_line_spacing(doc.paragraphs[-1], after=10)

# === EDUCATION ===
add_section_title(doc, "EDUCATION & CERTIFICATION")
for edu in education:
    if "–" in edu["university"]:
        uni, location = edu["university"].split("–", 1)
    else:
        uni, location = edu["university"], ""

    p = doc.add_paragraph()
    run_uni = p.add_run(uni.strip() + " – ")
    set_run_style(run_uni, bold=True, size=11)
    run_loc = p.add_run(location.strip())
    set_run_style(run_loc, size=11)
    run_loc.font.italic = True
    p.paragraph_format.space_after = Pt(0)

    p2 = doc.add_paragraph()
    run_degree = p2.add_run(edu["degree"])
    set_run_style(run_degree, size=11)
    p2.paragraph_format.space_before = Pt(0)
    p2.paragraph_format.space_after = Pt(4)

# === SAVE DOCUMENT ===
doc.save(output_path)
print(f"✅ Resume saved as: {output_path}")

# Try to open the generated file with the OS default application.
try:
    if os.name == 'nt':
        # Windows
        os.startfile(output_path)
    elif platform.system() == 'Darwin':
        # macOS
        subprocess.run(['open', output_path], check=False)
    else:
        # Linux and other POSIX
        subprocess.run(['xdg-open', output_path], check=False)
except Exception as e:
    print(f"Could not open file automatically: {e}")
