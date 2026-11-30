import os
import sys
from pathlib import Path

# --- REPORT GENERATOR SCRIPT ---
# Generates comprehensive tutorial reports in DOCX and PDF formats
# mirroring the structure and depth of KELOMPOK7_05TPLP010_MLP14.pdf
# adapted for Cleveland Heart Disease dataset.

import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

import reportlab
from reportlab.lib.pagesizes import A4
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, PageBreak, KeepTogether, Preformatted, HRFlowable
)
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib import colors
from reportlab.pdfgen import canvas

print("Libraries imported successfully.")

