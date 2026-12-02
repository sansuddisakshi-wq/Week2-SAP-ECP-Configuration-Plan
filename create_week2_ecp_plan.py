# Re-create the Week 2 ECP plan.
# Requires: pip install python-docx
# Run: python create_week2_ecp_plan.py
# This script expects to be saved in the same folder as the output document.
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
import os

# For reproducibility, copy this script and the generated Word document together.
# The detailed content is in the Word file; this script creates a fresh copy
# with the document title and section outline in the same folder.
d = Document()
d.add_heading('SAP SuccessFactors Employee Central Payroll', 0)
d.add_heading('Configuration & Customization Plan — Week 2', 1)
d.add_paragraph('This is a reproducible starter. The accompanying delivered DOCX contains the full detailed plan, tables, test cases, and process/data-flow summaries.')
for heading in [
 'Configuration blueprint overview: Employee Central, integration and payroll layers',
 'Primary configuration areas: organization, pay groups, wage types, rules, time, benefits, tax, payment, roles, reporting and audit',
 'Customization proposals with rationale and guardrails',
 'Integration strategy: HR systems, third-party payroll, API and batch patterns',
 'Testing strategy: unit, SIT, parallel payroll, UAT, regression and security',
 'Configuration process and end-to-end data-flow summaries',
 'Security, cutover, risks, deliverables and conclusion'
]:
 d.add_paragraph(heading, style='List Bullet')
target = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'Week2_ECP_Configuration_Customization_Plan.docx')
d.save(target)
print('Created:', target)
