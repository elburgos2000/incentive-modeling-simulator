import os
import csv
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import parse_xml, OxmlElement
from docx.oxml.ns import nsdecls, qn

output_dir = r"C:\Users\YOUR_USER\.gemini\antigravity\scratch\propuesta_subida_bonos"
excel_path = os.path.join(output_dir, "Propuesta_Subida_Bonos_Telco_Client_Octubre2026.xlsx")
word_path = os.path.join(output_dir, "Highlight_y_Propuesta_Subida_Bonos_Telco_Client.docx")

print("Building Excel and Word documents...")
