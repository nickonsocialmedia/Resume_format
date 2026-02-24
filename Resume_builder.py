from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
from docx.enum.text import WD_BREAK
import os

# Create new doc
doc = Document()

# Add margins
sections = doc.sections
for section in sections:
    section.top_margin = Inches(0.5)
    section.bottom_margin = Inches(0.5)
    section.left_margin = Inches(0.7)
    section.right_margin = Inches(0.7)

# Add cover letter to the top of doc
cover = doc.add_paragraph()
cover.alignment = WD_PARAGRAPH_ALIGNMENT.LEFT
cover_text = """ Cover Letter Goes Here
"""
cover.add_run(cover_text)

# Add a page break after cover letter
cover.add_run().add_break(WD_BREAK.PAGE)

#Craates Border Tables Formats Margins
table = doc.add_table(rows=1, cols=1)
table.autofit = False
cell = table.cell(0,0)
cell.width = Inches(6.5)
cell.height = Inches(10)
cell.margin_top = Inches(0.1)
cell.margin_bottom = Inches(0.1)
cell.margin_left = Inches(0.1)
cell.margin_right = Inches(0.1)

# This is where you add your resume.
paragraph = cell.add_paragraph()
paragraph.alignment = WD_PARAGRAPH_ALIGNMENT.LEFT
run = paragraph.add_run(""" Resume Goes Here
""")

# Make sure folder exists
os.makedirs("/home/usr_name/resume_code_output", exist_ok=True)

# Save file
doc.save("/home/usr_name/resume_code_output/Your_Name_CV.docx")
print("CV with cover letter saved successfully!")
