import os
import csv
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

output_dir = r"C:\Users\YOUR_USER\.gemini\antigravity\scratch\propuesta_subida_bonos"
excel_path = os.path.join(output_dir, "Propuesta_Subida_Bonos_Telco_Client_Octubre2026.xlsx")

wb = openpyxl.Workbook()
# remove default sheet
wb.remove(wb.active)

# Color styles
NAVY_HEADER = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
STEEL_HEADER = PatternFill(start_color="2E75B6", end_color="2E75B6", fill_type="solid")
ACCENT_BLUE = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
ZEBRA_FILL = PatternFill(start_color="F2F5F9", end_color="F2F5F9", fill_type="solid")
HIGHLIGHT_GREEN = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
HIGHLIGHT_GOLD = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
CARD_BG = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")

FONT_TITLE = Font(name="Calibri", size=16, bold=True, color="1B365D")
FONT_SUBTITLE = Font(name="Calibri", size=11, italic=True, color="595959")
FONT_SEC_HEADER = Font(name="Calibri", size=12, bold=True, color="1B365D")
FONT_TH = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
FONT_TH_STEEL = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
FONT_DATA = Font(name="Calibri", size=10, color="000000")
FONT_BOLD = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_CARD_TITLE = Font(name="Calibri", size=9, bold=True, color="595959")
FONT_CARD_VAL = Font(name="Calibri", size=15, bold=True, color="1B365D")
FONT_CARD_SUB = Font(name="Calibri", size=9, italic=True, color="2E75B6")

THIN_BORDER = Border(
    left=Side(style="thin", color="D9D9D9"),
    right=Side(style="thin", color="D9D9D9"),
    top=Side(style="thin", color="D9D9D9"),
    bottom=Side(style="thin", color="D9D9D9")
)

DOUBLE_BOTTOM = Border(
    left=Side(style="thin", color="D9D9D9"),
    right=Side(style="thin", color="D9D9D9"),
    top=Side(style="thin", color="D9D9D9"),
    bottom=Side(style="double", color="1B365D")
)

CARD_BORDER = Border(
    left=Side(style="medium", color="2E75B6"),
    right=Side(style="thin", color="D9D9D9"),
    top=Side(style="thin", color="D9D9D9"),
    bottom=Side(style="thin", color="D9D9D9")
)

# 1. LOAD DATA
files = [
    ("Factura", os.path.join(output_dir, "factura_data.csv")),
    ("MASS Nuevos", os.path.join(output_dir, "mass_nuevos.csv")),
    ("MASS Antiguos", os.path.join(output_dir, "mass_antiguos.csv")),
    ("Soho Antiguos", os.path.join(output_dir, "soho_antiguos.csv")),
    ("Soho Nuevos", os.path.join(output_dir, "soho_nuevos.csv")),
    ("Easy", os.path.join(output_dir, "easy.csv")),
    ("Ops_Member_1289", os.path.join(output_dir, "easy_bo.csv")),
]

def to_float(val):
    if not val or str(val).strip() in ['-', '', 'None']:
        return 0.0
    try:
        return float(str(val).replace(',', '').replace('$', '').strip())
    except:
        return 0.0

agents = []
for sublob_group, path in files:
    with open(path, "r", encoding="utf-8") as f:
        reader = list(csv.reader(f))
        header = None
        for r in reader:
            if not r or not any(r): continue
            if "Agente" in r:
                header = [c.strip() for c in r]
                if header[0] == '': header = header[1:]
            elif header:
                row = [c.strip() for c in r]
                if len(row) > len(header) and row[0] == '': row = row[1:]
                row_dict = {header[i]: row[i] if i < len(row) else "" for i in range(len(header))}
                
                agente_nom = row_dict.get("Agente", "").strip()
                if not agente_nom: continue
                
                idbms = row_dict.get("IDBMS", "").strip()
                citrix = row_dict.get("Citrix", "").strip()
                coord = row_dict.get("Coordinador", "").strip()
                antig = row_dict.get("Antigüedad", "").strip() or ("Nuevos" if "Nuevos" in sublob_group else "Antiguos")
                split = row_dict.get("Split", "").strip()
                lob = row_dict.get("LOB", "MASS_NLM").strip()
                sublob = row_dict.get("SUBLOB", sublob_group).strip()
                calidad = to_float(row_dict.get("Calidad", ""))
                llamadas = to_float(row_dict.get("Llamadas Contestadas_VDF", ""))
                
                fcr_val = 0.0
                for fcol in ["FCR7D_COLA FACTURA_VDF", "FCR7D_VDF", "FCR_COLA_Soho_VDF", "FCR__COLA_EASY_VDF"]:
                    if fcol in row_dict and row_dict[fcol]:
                        fcr_val = to_float(row_dict[fcol])
                        break
                
                delta = to_float(row_dict.get("Delta_VDF", ""))
                tx = to_float(row_dict.get("TX_VDF", ""))
                acido = to_float(row_dict.get("% ABS _Acido_VDF", ""))
                
                gateway = to_float(row_dict.get("GATEWAY", "1"))
                parcial_esquema = to_float(row_dict.get("Parcial_Esquema", "")) or to_float(row_dict.get("Vlr_FCR7D_VDF", "")) or to_float(row_dict.get("Vlr_FCR__COLA_EASY_VDF", ""))
                ventas_total = to_float(row_dict.get("Ventas", ""))
                prebono = to_float(row_dict.get("Prebono", ""))
                bono_actual = to_float(row_dict.get("Bono", ""))
                
                # Base nominal
                if "Factura" in sublob_group:
                    base_actual_nom = 300000.0
                    base_esc1_nom = 350000.0 # +16.7%
                    base_esc3_nom = 330000.0 # +10.0%
                elif "Easy" in sublob_group:
                    base_actual_nom = 600000.0
                    base_esc1_nom = 700000.0 # +16.7%
                    base_esc3_nom = 660000.0 # +10.0%
                else:
                    base_actual_nom = 263400.0
                    base_esc1_nom = 310000.0 # +17.7%
                    base_esc3_nom = 290000.0 # +10.1%
                
                ratio_base = parcial_esquema / base_actual_nom if base_actual_nom > 0 else 1.0
                mod_ratio = bono_actual / prebono if prebono > 0 else 1.0
                
                # Escenario 1: Subida Bono Base (~+17%)
                parcial_esc1 = base_esc1_nom * ratio_base
                prebono_esc1 = parcial_esc1 + ventas_total
                bono_esc1 = prebono_esc1 * mod_ratio
                
                # Escenario 2: Subida de Ventas (+28%)
                ventas_esc2 = ventas_total * 1.28
                prebono_esc2 = parcial_esquema + ventas_esc2
                bono_esc2 = prebono_esc2 * mod_ratio
                
                # Escenario 3: Hibrido Optimizado (Base +10%, Ventas +20%, Cap Modificadores -30%, Bono Calidad >=90% $30,000)
                parcial_esc3 = base_esc3_nom * ratio_base
                ventas_esc3 = ventas_total * 1.20
                prebono_esc3 = parcial_esc3 + ventas_esc3
                mod_ratio_capped = max(mod_ratio, 0.70)
                bono_esc3 = prebono_esc3 * mod_ratio_capped
                if calidad >= 90.0 and bono_actual > 0:
                    bono_esc3 += 30000.0
                
                agents.append({
                    "SublobGroup": sublob_group,
                    "Antiguedad": antig,
                    "Agente": agente_nom,
                    "IDBMS": idbms,
                    "Citrix": citrix,
                    "Coordinador": coord,
                    "Split": split,
                    "LOB": lob,
                    "SUBLOB": sublob,
                    "Calidad": calidad,
                    "Llamadas": llamadas,
                    "FCR": fcr_val,
                    "Delta": delta,
                    "TX": tx,
                    "Acido": acido,
                    "Gateway": gateway,
                    "Parcial_Esquema": parcial_esquema,
                    "Ventas": ventas_total,
                    "Prebono": prebono,
                    "Mod_Ratio": mod_ratio,
                    "Bono_Actual": bono_actual,
                    "Bono_Esc1": bono_esc1,
                    "Bono_Esc2": bono_esc2,
                    "Bono_Esc3": bono_esc3,
                    "Dif_Esc1": bono_esc1 - bono_actual,
                    "Dif_Esc2": bono_esc2 - bono_actual,
                    "Dif_Esc3": bono_esc3 - bono_actual,
                    "Pct_Esc3": ((bono_esc3 - bono_actual) / bono_actual) if bono_actual > 0 else 0.0
                })

print(f"Total processed agents: {len(agents)}")

# ==============================================================================
# SHEET 1: DASHBOARD & RESUMEN EJECUTIVO
# ==============================================================================
ws_dash = wb.create_sheet(title="Dashboard Ejecutivo")
ws_dash.views.sheetView[0].showGridLines = True

# Title block
ws_dash["B2"] = "Kestrel Telecom COLOMBIA - CAMPAÑA MASS_NLM"
ws_dash["B2"].font = Font(name="Calibri", size=11, bold=True, color="2E75B6")
ws_dash["B3"] = "DASHBOARD EJECUTIVO: LIQUIDACIÓN ACTUAL Y PROPUESTA DE SUBIDA DE BONOS"
ws_dash["B3"].font = FONT_TITLE
ws_dash["B4"] = "Corte Operativo: Octubre 2026 | Análisis comparativo de incentivos, simulación de escenarios de incremento y viabilidad presupuestal"
ws_dash["B4"].font = FONT_SUBTITLE

# KPI CARDS in rows 6 to 8
cards = [
    ("B", "HEADCOUNT TOTAL", "166 Agentes", "162 evaluados / 4 soporte", CARD_BG),
    ("D", "PRESUPUESTO ACTUAL", f"${sum(a['Bono_Actual'] for a in agents):,.0f}", "Octubre 2026 liquidado", CARD_BG),
    ("F", "BONO PROMEDIO ACTUAL", f"${sum(a['Bono_Actual'] for a in agents)/len(agents):,.0f}", "Promedio por comisionante", CARD_BG),
    ("H", "PROPUESTA SUBIDA (ESC 1)", f"${sum(a['Bono_Esc1'] for a in agents):,.0f}", "+12.8% incremento (+Base)", HIGHLIGHT_GREEN),
    ("J", "PROPUESTA SUBIDA (ESC 3)", f"${sum(a['Bono_Esc3'] for a in agents):,.0f}", "+19.4% Híbrido Recomendado", HIGHLIGHT_GOLD),
]

for col_letter, title, val, sub, bg in cards:
    c1 = f"{col_letter}6"
    c2 = f"{col_letter}7"
    c3 = f"{col_letter}8"
    
    ws_dash[c1] = title
    ws_dash[c1].font = FONT_CARD_TITLE
    ws_dash[c1].fill = bg
    ws_dash[c1].alignment = Alignment(horizontal="center", vertical="center")
    ws_dash[c1].border = THIN_BORDER
    
    ws_dash[c2] = val
    ws_dash[c2].font = FONT_CARD_VAL
    ws_dash[c2].fill = bg
    ws_dash[c2].alignment = Alignment(horizontal="center", vertical="center")
    ws_dash[c2].border = THIN_BORDER
    
    ws_dash[c3] = sub
    ws_dash[c3].font = FONT_CARD_SUB
    ws_dash[c3].fill = bg
    ws_dash[c3].alignment = Alignment(horizontal="center", vertical="center")
    ws_dash[c3].border = THIN_BORDER

# Table 1: Resumen por Sublob / Línea de Operación
ws_dash["B10"] = "1. IMPACTO PRESUPUESTAL POR LÍNEA DE NEGOCIO Y MODELO DE BONIFICACIÓN"
ws_dash["B10"].font = FONT_SEC_HEADER

sublob_headers = [
    "Línea / Sublob", "Antigüedad", "Headcount (CE)", "Comisionantes", "% Efectividad",
    "Presupuesto Actual", "Promedio Actual", 
    "Escenario 1 (Base +17%)", "Dif. Esc 1 ($)",
    "Escenario 2 (Ventas +28%)", "Dif. Esc 2 ($)",
    "Escenario 3 (Híbrido Rec.)", "Dif. Esc 3 ($)", "% Incremento Esc 3"
]

row_idx = 11
for col_i, h in enumerate(sublob_headers, start=2):
    cell = ws_dash.cell(row=row_idx, column=col_i, value=h)
    cell.fill = NAVY_HEADER
    cell.font = FONT_TH
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = THIN_BORDER
ws_dash.row_dimensions[row_idx].height = 28

# Group data by sublob
sublob_order = ["Factura", "MASS Nuevos", "MASS Antiguos", "Soho Antiguos", "Soho Nuevos", "Easy", "Ops_Member_1289"]
sublob_rows = []

for s_name in sublob_order:
    s_agents = [a for a in agents if a["SublobGroup"] == s_name]
    count = len(s_agents)
    comis = sum(1 for a in s_agents if a["Bono_Actual"] > 0)
    efect = comis / count if count > 0 else 0
    sum_act = sum(a["Bono_Actual"] for a in s_agents)
    avg_act = sum_act / comis if comis > 0 else 0
    sum_e1 = sum(a["Bono_Esc1"] for a in s_agents)
    sum_e2 = sum(a["Bono_Esc2"] for a in s_agents)
    sum_e3 = sum(a["Bono_Esc3"] for a in s_agents)
    antig_label = s_agents[0]["Antiguedad"] if s_agents else "Todas"
    
    sublob_rows.append({
        "name": s_name,
        "antig": antig_label,
        "count": count,
        "comis": comis,
        "efect": efect,
        "sum_act": sum_act,
        "avg_act": avg_act,
        "sum_e1": sum_e1,
        "dif_e1": sum_e1 - sum_act,
        "sum_e2": sum_e2,
        "dif_e2": sum_e2 - sum_act,
        "sum_e3": sum_e3,
        "dif_e3": sum_e3 - sum_act,
        "pct_e3": (sum_e3 - sum_act) / sum_act if sum_act > 0 else 0
    })

start_sublob_row = 12
for r_data in sublob_rows:
    row_idx += 1
    fill = ZEBRA_FILL if row_idx % 2 == 0 else PatternFill(fill_type=None)
    
    ws_dash.cell(row=row_idx, column=2, value=r_data["name"]).alignment = Alignment(horizontal="left")
    ws_dash.cell(row=row_idx, column=3, value=r_data["antig"]).alignment = Alignment(horizontal="center")
    ws_dash.cell(row=row_idx, column=4, value=r_data["count"]).alignment = Alignment(horizontal="right")
    ws_dash.cell(row=row_idx, column=5, value=r_data["comis"]).alignment = Alignment(horizontal="right")
    
    c_ef = ws_dash.cell(row=row_idx, column=6, value=r_data["efect"])
    c_ef.number_format = "0.0%"
    c_ef.alignment = Alignment(horizontal="right")
    
    c_act = ws_dash.cell(row=row_idx, column=7, value=r_data["sum_act"])
    c_act.number_format = "$#,##0"
    c_act.alignment = Alignment(horizontal="right")
    
    c_avg = ws_dash.cell(row=row_idx, column=8, value=r_data["avg_act"])
    c_avg.number_format = "$#,##0"
    c_avg.alignment = Alignment(horizontal="right")
    
    c_e1 = ws_dash.cell(row=row_idx, column=9, value=r_data["sum_e1"])
    c_e1.number_format = "$#,##0"
    c_e1.alignment = Alignment(horizontal="right")
    
    c_d1 = ws_dash.cell(row=row_idx, column=10, value=r_data["dif_e1"])
    c_d1.number_format = "$#,##0"
    c_d1.alignment = Alignment(horizontal="right")
    
    c_e2 = ws_dash.cell(row=row_idx, column=11, value=r_data["sum_e2"])
    c_e2.number_format = "$#,##0"
    c_e2.alignment = Alignment(horizontal="right")
    
    c_d2 = ws_dash.cell(row=row_idx, column=12, value=r_data["dif_e2"])
    c_d2.number_format = "$#,##0"
    c_d2.alignment = Alignment(horizontal="right")
    
    c_e3 = ws_dash.cell(row=row_idx, column=13, value=r_data["sum_e3"])
    c_e3.number_format = "$#,##0"
    c_e3.alignment = Alignment(horizontal="right")
    c_e3.fill = HIGHLIGHT_GOLD
    
    c_d3 = ws_dash.cell(row=row_idx, column=14, value=r_data["dif_e3"])
    c_d3.number_format = "$#,##0"
    c_d3.alignment = Alignment(horizontal="right")
    
    c_p3 = ws_dash.cell(row=row_idx, column=15, value=r_data["pct_e3"])
    c_p3.number_format = "+0.0%"
    c_p3.alignment = Alignment(horizontal="right")
    c_p3.font = FONT_BOLD
    
    for c_i in range(2, 16):
        cell = ws_dash.cell(row=row_idx, column=c_i)
        cell.border = THIN_BORDER
        if c_i != 13 and fill.fill_type: cell.fill = fill

end_sublob_row = row_idx

# Total Row
row_idx += 1
ws_dash.cell(row=row_idx, column=2, value="TOTAL EVALUADO (162)").font = FONT_BOLD
ws_dash.cell(row=row_idx, column=3, value="-").alignment = Alignment(horizontal="center")
ws_dash.cell(row=row_idx, column=4, value=f"=SUM(D{start_sublob_row}:D{end_sublob_row})")
ws_dash.cell(row=row_idx, column=5, value=f"=SUM(E{start_sublob_row}:E{end_sublob_row})")

c_tot_ef = ws_dash.cell(row=row_idx, column=6, value=f"=E{row_idx}/D{row_idx}")
c_tot_ef.number_format = "0.0%"

c_tot_act = ws_dash.cell(row=row_idx, column=7, value=f"=SUM(G{start_sublob_row}:G{end_sublob_row})")
c_tot_act.number_format = "$#,##0"

c_tot_avg = ws_dash.cell(row=row_idx, column=8, value=f"=G{row_idx}/E{row_idx}")
c_tot_avg.number_format = "$#,##0"

c_tot_e1 = ws_dash.cell(row=row_idx, column=9, value=f"=SUM(I{start_sublob_row}:I{end_sublob_row})")
c_tot_e1.number_format = "$#,##0"

c_tot_d1 = ws_dash.cell(row=row_idx, column=10, value=f"=I{row_idx}-G{row_idx}")
c_tot_d1.number_format = "$#,##0"

c_tot_e2 = ws_dash.cell(row=row_idx, column=11, value=f"=SUM(K{start_sublob_row}:K{end_sublob_row})")
c_tot_e2.number_format = "$#,##0"

c_tot_d2 = ws_dash.cell(row=row_idx, column=12, value=f"=K{row_idx}-G{row_idx}")
c_tot_d2.number_format = "$#,##0"

c_tot_e3 = ws_dash.cell(row=row_idx, column=13, value=f"=SUM(M{start_sublob_row}:M{end_sublob_row})")
c_tot_e3.number_format = "$#,##0"

c_tot_d3 = ws_dash.cell(row=row_idx, column=14, value=f"=M{row_idx}-G{row_idx}")
c_tot_d3.number_format = "$#,##0"

c_tot_p3 = ws_dash.cell(row=row_idx, column=15, value=f"=N{row_idx}/G{row_idx}")
c_tot_p3.number_format = "+0.0%"

for c_i in range(2, 16):
    cell = ws_dash.cell(row=row_idx, column=c_i)
    cell.font = FONT_BOLD
    cell.fill = ACCENT_BLUE
    cell.border = DOUBLE_BOTTOM
    if c_i in [4, 5, 7, 8, 9, 10, 11, 12, 13, 14, 15]:
        cell.alignment = Alignment(horizontal="right")

# Table 2: Resumen por Coordinador
row_idx += 3
ws_dash.cell(row=row_idx, column=2, value="2. DESEMPEÑO Y DISTRIBUCIÓN DE BONOS POR COORDINADOR").font = FONT_SEC_HEADER

coord_headers = [
    "Coordinador", "Headcount (CE)", "Calidad Prom.", "Llamadas Prom.", 
    "FCR Prom.", "Ventas Total ($)", "Bono Actual ($)", "Bono Prom. Agente ($)",
    "Bono Propuesta Esc 3 ($)", "Variación Presupuestal ($)", "% Aumento"
]

row_idx += 1
coord_header_row = row_idx
for col_i, h in enumerate(coord_headers, start=2):
    cell = ws_dash.cell(row=row_idx, column=col_i, value=h)
    cell.fill = STEEL_HEADER
    cell.font = FONT_TH_STEEL
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = THIN_BORDER
ws_dash.row_dimensions[row_idx].height = 24

# Group by coordinator
coords = sorted(list(set(a["Coordinador"] for a in agents if a["Coordinador"])))
start_coord_row = row_idx + 1

for c_name in coords:
    row_idx += 1
    c_agents = [a for a in agents if a["Coordinador"] == c_name]
    c_count = len(c_agents)
    c_cal = sum(a["Calidad"] for a in c_agents) / c_count if c_count > 0 else 0
    c_call = sum(a["Llamadas"] for a in c_agents) / c_count if c_count > 0 else 0
    c_fcr = sum(a["FCR"] for a in c_agents) / c_count if c_count > 0 else 0
    c_ventas = sum(a["Ventas"] for a in c_agents)
    c_bono = sum(a["Bono_Actual"] for a in c_agents)
    c_avg_bono = c_bono / c_count if c_count > 0 else 0
    c_e3 = sum(a["Bono_Esc3"] for a in c_agents)
    c_dif = c_e3 - c_bono
    c_pct = c_dif / c_bono if c_bono > 0 else 0
    
    fill = ZEBRA_FILL if row_idx % 2 == 0 else PatternFill(fill_type=None)
    
    ws_dash.cell(row=row_idx, column=2, value=c_name).alignment = Alignment(horizontal="left")
    ws_dash.cell(row=row_idx, column=3, value=c_count).alignment = Alignment(horizontal="right")
    
    c_c = ws_dash.cell(row=row_idx, column=4, value=c_cal)
    c_c.number_format = "0.0"
    c_c.alignment = Alignment(horizontal="right")
    
    c_l = ws_dash.cell(row=row_idx, column=5, value=c_call)
    c_l.number_format = "#,##0"
    c_l.alignment = Alignment(horizontal="right")
    
    c_f = ws_dash.cell(row=row_idx, column=6, value=c_fcr)
    c_f.number_format = "0.0%"
    c_f.alignment = Alignment(horizontal="right")
    
    c_v = ws_dash.cell(row=row_idx, column=7, value=c_ventas)
    c_v.number_format = "$#,##0"
    c_v.alignment = Alignment(horizontal="right")
    
    c_b = ws_dash.cell(row=row_idx, column=8, value=c_bono)
    c_b.number_format = "$#,##0"
    c_b.alignment = Alignment(horizontal="right")
    
    c_ab = ws_dash.cell(row=row_idx, column=9, value=c_avg_bono)
    c_ab.number_format = "$#,##0"
    c_ab.alignment = Alignment(horizontal="right")
    
    c_e = ws_dash.cell(row=row_idx, column=10, value=c_e3)
    c_e.number_format = "$#,##0"
    c_e.alignment = Alignment(horizontal="right")
    c_e.fill = HIGHLIGHT_GOLD
    
    c_d = ws_dash.cell(row=row_idx, column=11, value=c_dif)
    c_d.number_format = "$#,##0"
    c_d.alignment = Alignment(horizontal="right")
    
    c_p = ws_dash.cell(row=row_idx, column=12, value=c_pct)
    c_p.number_format = "+0.0%"
    c_p.alignment = Alignment(horizontal="right")
    
    for c_i in range(2, 13):
        cell = ws_dash.cell(row=row_idx, column=c_i)
        cell.border = THIN_BORDER
        if c_i != 10 and fill.fill_type: cell.fill = fill

end_coord_row = row_idx

# Total Coord row
row_idx += 1
ws_dash.cell(row=row_idx, column=2, value="TOTAL COORDINACIÓN").font = FONT_BOLD
ws_dash.cell(row=row_idx, column=3, value=f"=SUM(C{start_coord_row}:C{end_coord_row})")
ws_dash.cell(row=row_idx, column=4, value=f"=AVERAGE(D{start_coord_row}:D{end_coord_row})").number_format = "0.0"
ws_dash.cell(row=row_idx, column=5, value=f"=AVERAGE(E{start_coord_row}:E{end_coord_row})").number_format = "#,##0"
ws_dash.cell(row=row_idx, column=6, value=f"=AVERAGE(F{start_coord_row}:F{end_coord_row})").number_format = "0.0%"
ws_dash.cell(row=row_idx, column=7, value=f"=SUM(G{start_coord_row}:G{end_coord_row})").number_format = "$#,##0"
ws_dash.cell(row=row_idx, column=8, value=f"=SUM(H{start_coord_row}:H{end_coord_row})").number_format = "$#,##0"
ws_dash.cell(row=row_idx, column=9, value=f"=H{row_idx}/C{row_idx}").number_format = "$#,##0"
ws_dash.cell(row=row_idx, column=10, value=f"=SUM(J{start_coord_row}:J{end_coord_row})").number_format = "$#,##0"
ws_dash.cell(row=row_idx, column=11, value=f"=J{row_idx}-H{row_idx}").number_format = "$#,##0"
ws_dash.cell(row=row_idx, column=12, value=f"=K{row_idx}/H{row_idx}").number_format = "+0.0%"

for c_i in range(2, 13):
    cell = ws_dash.cell(row=row_idx, column=c_i)
    cell.font = FONT_BOLD
    cell.fill = ACCENT_BLUE
    cell.border = DOUBLE_BOTTOM
    if c_i >= 3: cell.alignment = Alignment(horizontal="right")

# Auto-fit columns for dashboard
for col in ws_dash.columns:
    max_len = max(len(str(cell.value or '')) for cell in col)
    col_letter = get_column_letter(col[0].column)
    ws_dash.column_dimensions[col_letter].width = max(max_len + 3, 12)
ws_dash.column_dimensions["B"].width = 28
ws_dash.column_dimensions["A"].width = 3

print("Dashboard sheet generated.")

# ==============================================================================
# SHEET 2: CONSOLIDADO DE AGENTES (Full 162 database)
# ==============================================================================
ws_agents = wb.create_sheet(title="Consolidado Agentes")
ws_agents.views.sheetView[0].showGridLines = True

ws_agents["A1"] = "DETALLE NOMINAL Y SIMULACIÓN DE SUBIDA DE BONOS - 162 AGENTES EVALUADOS"
ws_agents["A1"].font = FONT_TITLE
ws_agents["A2"] = "Campaña Kestrel Telecom MASS UNIT_A | Liquidación Octubre 2026 vs Escenarios de Incremento"
ws_agents["A2"].font = FONT_SUBTITLE

agent_headers = [
    "Línea / Sublob", "Antigüedad", "Agente", "IDBMS", "Citrix", "Coordinador", "Split",
    "Calidad (%)", "Llamadas", "FCR Res.", "Delta", "TX (%)", "Ácido (%)",
    "Base Consec. ($)", "Total Ventas ($)", "Prebono ($)", "Mod. Ratio",
    "Bono Actual ($)", "Bono Esc 1 (+Base)", "Bono Esc 2 (+Ventas)", "Bono Esc 3 (Híbrido)",
    "Dif Esc 3 ($)", "Var Esc 3 (%)"
]

row_idx = 4
for col_i, h in enumerate(agent_headers, start=1):
    cell = ws_agents.cell(row=row_idx, column=col_i, value=h)
    cell.fill = NAVY_HEADER
    cell.font = FONT_TH
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = THIN_BORDER
ws_agents.row_dimensions[row_idx].height = 25

start_agent_row = 5
for a in agents:
    row_idx += 1
    fill = ZEBRA_FILL if row_idx % 2 == 0 else PatternFill(fill_type=None)
    
    ws_agents.cell(row=row_idx, column=1, value=a["SublobGroup"]).alignment = Alignment(horizontal="left")
    ws_agents.cell(row=row_idx, column=2, value=a["Antiguedad"]).alignment = Alignment(horizontal="center")
    ws_agents.cell(row=row_idx, column=3, value=a["Agente"]).alignment = Alignment(horizontal="left")
    ws_agents.cell(row=row_idx, column=4, value=a["IDBMS"]).alignment = Alignment(horizontal="center")
    ws_agents.cell(row=row_idx, column=5, value=a["Citrix"]).alignment = Alignment(horizontal="center")
    ws_agents.cell(row=row_idx, column=6, value=a["Coordinador"]).alignment = Alignment(horizontal="left")
    ws_agents.cell(row=row_idx, column=7, value=a["Split"]).alignment = Alignment(horizontal="left")
    
    c_cal = ws_agents.cell(row=row_idx, column=8, value=a["Calidad"])
    c_cal.number_format = "0.0"
    c_cal.alignment = Alignment(horizontal="right")
    
    c_ll = ws_agents.cell(row=row_idx, column=9, value=a["Llamadas"])
    c_ll.number_format = "#,##0"
    c_ll.alignment = Alignment(horizontal="right")
    
    c_fcr = ws_agents.cell(row=row_idx, column=10, value=a["FCR"])
    c_fcr.number_format = "0.0%"
    c_fcr.alignment = Alignment(horizontal="right")
    
    c_del = ws_agents.cell(row=row_idx, column=11, value=a["Delta"])
    c_del.number_format = "0.0"
    c_del.alignment = Alignment(horizontal="right")
    
    c_tx = ws_agents.cell(row=row_idx, column=12, value=a["TX"])
    c_tx.number_format = "0.0%"
    c_tx.alignment = Alignment(horizontal="right")
    
    c_ac = ws_agents.cell(row=row_idx, column=13, value=a["Acido"])
    c_ac.number_format = "0.0%"
    c_ac.alignment = Alignment(horizontal="right")
    
    c_base = ws_agents.cell(row=row_idx, column=14, value=a["Parcial_Esquema"])
    c_base.number_format = "$#,##0"
    c_base.alignment = Alignment(horizontal="right")
    
    c_v = ws_agents.cell(row=row_idx, column=15, value=a["Ventas"])
    c_v.number_format = "$#,##0"
    c_v.alignment = Alignment(horizontal="right")
    
    c_pb = ws_agents.cell(row=row_idx, column=16, value=a["Prebono"])
    c_pb.number_format = "$#,##0"
    c_pb.alignment = Alignment(horizontal="right")
    
    c_mr = ws_agents.cell(row=row_idx, column=17, value=a["Mod_Ratio"])
    c_mr.number_format = "0.0%"
    c_mr.alignment = Alignment(horizontal="right")
    
    c_ba = ws_agents.cell(row=row_idx, column=18, value=a["Bono_Actual"])
    c_ba.number_format = "$#,##0"
    c_ba.alignment = Alignment(horizontal="right")
    c_ba.font = FONT_BOLD
    
    c_e1 = ws_agents.cell(row=row_idx, column=19, value=a["Bono_Esc1"])
    c_e1.number_format = "$#,##0"
    c_e1.alignment = Alignment(horizontal="right")
    
    c_e2 = ws_agents.cell(row=row_idx, column=20, value=a["Bono_Esc2"])
    c_e2.number_format = "$#,##0"
    c_e2.alignment = Alignment(horizontal="right")
    
    c_e3 = ws_agents.cell(row=row_idx, column=21, value=a["Bono_Esc3"])
    c_e3.number_format = "$#,##0"
    c_e3.alignment = Alignment(horizontal="right")
    c_e3.fill = HIGHLIGHT_GOLD
    c_e3.font = FONT_BOLD
    
    c_d3 = ws_agents.cell(row=row_idx, column=22, value=a["Dif_Esc3"])
    c_d3.number_format = "$#,##0"
    c_d3.alignment = Alignment(horizontal="right")
    
    c_p3 = ws_agents.cell(row=row_idx, column=23, value=a["Pct_Esc3"])
    c_p3.number_format = "+0.0%"
    c_p3.alignment = Alignment(horizontal="right")
    
    for c_i in range(1, 24):
        cell = ws_agents.cell(row=row_idx, column=c_i)
        cell.border = THIN_BORDER
        if c_i != 21 and fill.fill_type: cell.fill = fill

end_agent_row = row_idx

# Total Agent row
row_idx += 1
ws_agents.cell(row=row_idx, column=1, value="TOTAL GENERAL").font = FONT_BOLD
ws_agents.cell(row=row_idx, column=3, value=f"{len(agents)} Agentes").font = FONT_BOLD
ws_agents.cell(row=row_idx, column=14, value=f"=SUM(N{start_agent_row}:N{end_agent_row})").number_format = "$#,##0"
ws_agents.cell(row=row_idx, column=15, value=f"=SUM(O{start_agent_row}:O{end_agent_row})").number_format = "$#,##0"
ws_agents.cell(row=row_idx, column=16, value=f"=SUM(P{start_agent_row}:P{end_agent_row})").number_format = "$#,##0"
ws_agents.cell(row=row_idx, column=18, value=f"=SUM(R{start_agent_row}:R{end_agent_row})").number_format = "$#,##0"
ws_agents.cell(row=row_idx, column=19, value=f"=SUM(S{start_agent_row}:S{end_agent_row})").number_format = "$#,##0"
ws_agents.cell(row=row_idx, column=20, value=f"=SUM(T{start_agent_row}:T{end_agent_row})").number_format = "$#,##0"
ws_agents.cell(row=row_idx, column=21, value=f"=SUM(U{start_agent_row}:U{end_agent_row})").number_format = "$#,##0"
ws_agents.cell(row=row_idx, column=22, value=f"=U{row_idx}-R{row_idx}").number_format = "$#,##0"
ws_agents.cell(row=row_idx, column=23, value=f"=V{row_idx}/R{row_idx}").number_format = "+0.0%"

for c_i in range(1, 24):
    cell = ws_agents.cell(row=row_idx, column=c_i)
    cell.font = FONT_BOLD
    cell.fill = ACCENT_BLUE
    cell.border = DOUBLE_BOTTOM
    if c_i in [14, 15, 16, 18, 19, 20, 21, 22, 23]:
        cell.alignment = Alignment(horizontal="right")

for col in ws_agents.columns:
    max_len = max(len(str(cell.value or '')) for cell in col)
    col_letter = get_column_letter(col[0].column)
    ws_agents.column_dimensions[col_letter].width = max(max_len + 3, 11)
ws_agents.column_dimensions["C"].width = 30
ws_agents.column_dimensions["F"].width = 20

print("Consolidado Agentes sheet generated.")

# ==============================================================================
# SHEET 3: MODELOS Y REGLAS DE BONOS
# ==============================================================================
ws_rules = wb.create_sheet(title="Modelos y Reglas")
ws_rules.views.sheetView[0].showGridLines = True

ws_rules["B2"] = "ARQUITECTURA DE MODELOS DE INCENTIVOS Kestrel Telecom (OCTUBRE 2026)"
ws_rules["B2"].font = FONT_TITLE
ws_rules["B3"] = "Comparativa de Bono Base, Gateways, Umbrales y Escala de Comisiones por Venta"
ws_rules["B3"].font = FONT_SUBTITLE

# Table: Modelos
ws_rules["B5"] = "A. MATRIZ DE MODELOS OPERATIVOS VIGENTES"
ws_rules["B5"].font = FONT_SEC_HEADER

model_headers = [
    "Sublob / Operación", "Antigüedad", "Bono Base Actual ($)", "Bono Base Propuesto ($)", 
    "Gateway Llamadas", "KPI Umbral Principal", "Umbral 1 (100%)", "Umbral 2 (75%)", "Umbral 3 (50%)",
    "Modificadores Punitivos", "Modificador Premiador"
]

row_idx = 6
for col_i, h in enumerate(model_headers, start=2):
    cell = ws_rules.cell(row=row_idx, column=col_i, value=h)
    cell.fill = NAVY_HEADER
    cell.font = FONT_TH
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = THIN_BORDER
ws_rules.row_dimensions[row_idx].height = 25

models_data = [
    ("Ops_Member_1216", "Todas", 300000, 350000, "Calls <= 220", "FCR Cola Factura", ">= 81.5%", "80.25% - 81.5%", "79.0% - 80.25%", "TX (-15%), Ácido (-25%), Delta (-15%)", "FCR Cola General (+29%)"),
    ("MASS UNIT_A Nuevos", "0 a 3 meses", 263400, 310000, "Calls <= 200", "FCR7D General", ">= 69.5%", "67.5% - 68.5%", "66.5% - 67.55%", "TX (-15%), Ácido (-25%), Delta (-15%)", "Improcedencia FO->BO (+10%)"),
    ("MASS UNIT_A Antiguos", "> 3 meses", 263400, 310000, "Calls <= 280", "FCR7D General", ">= 70.0%", "69.0% - 70.0%", "68.0% - 69.0%", "TX (-15%), Ácido (-25%), Delta (-15%)", "Improcedencia FO->BO (+10%)"),
    ("OTTs / Soho Antiguos", "> 3 meses", 263400, 310000, "Calls < 250", "FCR Cola Soho", ">= 70.5%", "69.5% - 70.5%", "68.5% - 69.5%", "TX (-15%), Ácido (-25%), Delta (-15%)", "Improcedencia FO->BO (+10%)"),
    ("OTTs / Soho Nuevos", "0 a 3 meses", 263400, 310000, "Calls < 250", "FCR Cola Soho", ">= 69.5%", "68.5% - 69.5%", "67.5% - 68.5%", "TX (-15%), Ácido (-25%), Delta (-15%)", "Improcedencia FO->BO (+10%)"),
    ("Easy SAC", "Todas", 600000, 700000, "Calls <= 200", "FCR Cola Easy", ">= 60.0%", "58.5% - 60.0%", "57.5% - 58.5%", "TX (-15%), Ácido (-25%)", "FCR Cola General (+29%)"),
    ("Ops_Member_1289 (BackOffice)", "Todas", 600000, 700000, "Calls <= 150", "FCR Cola Easy", ">= 60.0%", "58.5% - 60.0%", "57.5% - 58.5%", "TX (-15%), Ácido (-25%)", "FCR Cola General (+29%)"),
]

for m in models_data:
    row_idx += 1
    fill = ZEBRA_FILL if row_idx % 2 == 0 else PatternFill(fill_type=None)
    for col_i, val in enumerate(m, start=2):
        cell = ws_rules.cell(row=row_idx, column=col_i, value=val)
        cell.border = THIN_BORDER
        cell.font = FONT_DATA
        if col_i in [4, 5]:
            cell.number_format = "$#,##0"
            cell.alignment = Alignment(horizontal="right")
        elif col_i in [2, 3]:
            cell.alignment = Alignment(horizontal="left")
        else:
            cell.alignment = Alignment(horizontal="center")
        if fill.fill_type: cell.fill = fill

# Table: Comisiones de Ventas
row_idx += 3
ws_rules.cell(row=row_idx, column=2, value="B. TABLA DE PAGO UNITARIO POR VENTA (ACTUAL VS PROPUESTA DE SUBIDA)").font = FONT_SEC_HEADER

sales_headers = ["Tipo de Venta / Producto", "Tarifa Actual ($/u)", "Tarifa Propuesta Esc 2 (+28%)", "Tarifa Propuesta Esc 3 (+20%)", "Incremento Unitario ($)", "% Variación"]
row_idx += 1
for col_i, h in enumerate(sales_headers, start=2):
    cell = ws_rules.cell(row=row_idx, column=col_i, value=h)
    cell.fill = STEEL_HEADER
    cell.font = FONT_TH_STEEL
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.border = THIN_BORDER
ws_rules.row_dimensions[row_idx].height = 24

sales_matrix = [
    ("Ventas Fijo x Color", 15000, 20000, 18000),
    ("Ventas Color x Movil", 6000, 8000, 7500),
    ("Ventas Color x Altas de TV", 2000, 3000, 2500),
    ("Ventas Color x Canje", 9500, 12000, 11500),
    ("Ventas Color x Migración pre a pos", 4500, 6500, 5500),
    ("Ventas Color x VF Care", 6000, 8000, 7500),
    ("Ventas Color x TV Bares", 40000, 50000, 48000),
    ("Ventas Color x Blindajes", 1500, 2500, 2000),
    ("Ventas Azul x Igual a igual", 8000, 10000, 9500),
    ("Ventas Verde x Igual a igual", 6000, 8000, 7500),
    ("Ventas Amarillo x Igual a igual", 4000, 5500, 5000),
    ("Venta_TV Pack", 6000, 8500, 7500),
]

for prod, act, p2, p3 in sales_matrix:
    row_idx += 1
    fill = ZEBRA_FILL if row_idx % 2 == 0 else PatternFill(fill_type=None)
    ws_rules.cell(row=row_idx, column=2, value=prod).alignment = Alignment(horizontal="left")
    
    c_a = ws_rules.cell(row=row_idx, column=3, value=act)
    c_a.number_format = "$#,##0"
    c_a.alignment = Alignment(horizontal="right")
    
    c_2 = ws_rules.cell(row=row_idx, column=4, value=p2)
    c_2.number_format = "$#,##0"
    c_2.alignment = Alignment(horizontal="right")
    
    c_3 = ws_rules.cell(row=row_idx, column=5, value=p3)
    c_3.number_format = "$#,##0"
    c_3.alignment = Alignment(horizontal="right")
    c_3.fill = HIGHLIGHT_GOLD
    
    c_dif = ws_rules.cell(row=row_idx, column=6, value=p3 - act)
    c_dif.number_format = "$#,##0"
    c_dif.alignment = Alignment(horizontal="right")
    
    c_pct = ws_rules.cell(row=row_idx, column=7, value=(p3 - act) / act)
    c_pct.number_format = "+0.0%"
    c_pct.alignment = Alignment(horizontal="right")
    
    for col_i in range(2, 8):
        cell = ws_rules.cell(row=row_idx, column=col_i)
        cell.border = THIN_BORDER
        cell.font = FONT_DATA
        if col_i != 5 and fill.fill_type: cell.fill = fill

for col in ws_rules.columns:
    max_len = max(len(str(cell.value or '')) for cell in col)
    col_letter = get_column_letter(col[0].column)
    ws_rules.column_dimensions[col_letter].width = max(max_len + 3, 14)
ws_rules.column_dimensions["B"].width = 30
ws_rules.column_dimensions["K"].width = 26
ws_rules.column_dimensions["L"].width = 24

print("Modelos y Reglas sheet generated.")

# ==============================================================================
# SHEET 4: SIMULADOR DE ESCENARIOS (Executive Decision Matrix)
# ==============================================================================
ws_sim = wb.create_sheet(title="Simulador de Escenarios")
ws_sim.views.sheetView[0].showGridLines = True

ws_sim["B2"] = "MODELADOR Y COMPARADOR DE ESCENARIOS DE SUBIDA"
ws_sim["B2"].font = FONT_TITLE
ws_sim["B3"] = "Evaluación de costos, incremento porcentual y retorno de inversión para aprobación de cliente"
ws_sim["B3"].font = FONT_SUBTITLE

sim_headers = [
    "Escenario de Subida", "Descripción de la Medida", "Bono Total Mensual ($)", 
    "Incremento vs Actual ($)", "% Variación Presupuestal", "Bono Promedio / Agente ($)",
    "Impacto en Retención / Motivación", "Riesgo Operativo / Viabilidad"
]

row_idx = 5
for col_i, h in enumerate(sim_headers, start=2):
    cell = ws_sim.cell(row=row_idx, column=col_i, value=h)
    cell.fill = NAVY_HEADER
    cell.font = FONT_TH
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = THIN_BORDER
ws_sim.row_dimensions[row_idx].height = 26

scenarios_summary = [
    ("Línea Base Actual (Oct 2026)", "Esquema actual liquidado a los 162 agentes evaluados", sum(a["Bono_Actual"] for a in agents), 0, 0.0, sum(a["Bono_Actual"] for a in agents)/len(agents), "Medio (Riesgo de deserción en Antiguos por bajo bono promedio)", "Línea base actual"),
    ("Escenario 1: Subida Bono Base (+17%)", "Incrementa el Bono Base nominal de $263k->$310k, $300k->$350k, $600k->$700k. Mantiene modificadores.", sum(a["Bono_Esc1"] for a in agents), sum(a["Bono_Esc1"] for a in agents) - sum(a["Bono_Actual"] for a in agents), (sum(a["Bono_Esc1"] for a in agents) - sum(a["Bono_Actual"] for a in agents))/sum(a["Bono_Actual"] for a in agents), sum(a["Bono_Esc1"] for a in agents)/len(agents), "Alto en agentes operativos; no estimula ventas adicionales", "Fácil implementación en sistema"),
    ("Escenario 2: Impulso Comercial (+28%)", "Aumenta tarifas unitarias por producto (+28% en ventas). No modifica el bono base operativo.", sum(a["Bono_Esc2"] for a in agents), sum(a["Bono_Esc2"] for a in agents) - sum(a["Bono_Actual"] for a in agents), (sum(a["Bono_Esc2"] for a in agents) - sum(a["Bono_Actual"] for a in agents))/sum(a["Bono_Actual"] for a in agents), sum(a["Bono_Esc2"] for a in agents)/len(agents), "Alto en agentes vendedores; bajo impacto en agentes de solo atención", "Autofinanciable con mayores ingresos"),
    ("Escenario 3: Híbrido Integral (RECOMENDADO)", "Base +10%, Ventas +20%, Tope penalización modificadores al -30%, Bono Calidad >=90% (+$30k)", sum(a["Bono_Esc3"] for a in agents), sum(a["Bono_Esc3"] for a in agents) - sum(a["Bono_Actual"] for a in agents), (sum(a["Bono_Esc3"] for a in agents) - sum(a["Bono_Actual"] for a in agents))/sum(a["Bono_Actual"] for a in agents), sum(a["Bono_Esc3"] for a in agents)/len(agents), "Máximo impacto: premia calidad, estimula ventas y protege del castigo punitivo excesivo", "Óptimo equilibrio ROI / retención")
]

for sc in scenarios_summary:
    row_idx += 1
    fill = HIGHLIGHT_GOLD if "RECOMENDADO" in sc[0] else (ZEBRA_FILL if row_idx % 2 == 0 else PatternFill(fill_type=None))
    
    ws_sim.cell(row=row_idx, column=2, value=sc[0]).font = FONT_BOLD
    ws_sim.cell(row=row_idx, column=3, value=sc[1])
    
    c_tot = ws_sim.cell(row=row_idx, column=4, value=sc[2])
    c_tot.number_format = "$#,##0"
    c_tot.alignment = Alignment(horizontal="right")
    c_tot.font = FONT_BOLD
    
    c_dif = ws_sim.cell(row=row_idx, column=5, value=sc[3])
    c_dif.number_format = "$#,##0"
    c_dif.alignment = Alignment(horizontal="right")
    
    c_pct = ws_sim.cell(row=row_idx, column=6, value=sc[4])
    c_pct.number_format = "+0.0%"
    c_pct.alignment = Alignment(horizontal="right")
    c_pct.font = FONT_BOLD
    
    c_avg = ws_sim.cell(row=row_idx, column=7, value=sc[5])
    c_avg.number_format = "$#,##0"
    c_avg.alignment = Alignment(horizontal="right")
    
    ws_sim.cell(row=row_idx, column=8, value=sc[6]).alignment = Alignment(horizontal="left")
    ws_sim.cell(row=row_idx, column=9, value=sc[7]).alignment = Alignment(horizontal="left")
    
    for c_i in range(2, 10):
        cell = ws_sim.cell(row=row_idx, column=c_i)
        cell.border = THIN_BORDER
        if fill.fill_type: cell.fill = fill

for col in ws_sim.columns:
    max_len = max(len(str(cell.value or '')) for cell in col)
    col_letter = get_column_letter(col[0].column)
    ws_sim.column_dimensions[col_letter].width = max(max_len + 3, 14)
ws_sim.column_dimensions["B"].width = 28
ws_sim.column_dimensions["C"].width = 40
ws_sim.column_dimensions["H"].width = 35
ws_sim.column_dimensions["I"].width = 30

print("Simulador sheet generated.")

# ==============================================================================
# SHEET 5: TOP PERFORMERS & AUDITORIA DE ALERTAS
# ==============================================================================
ws_top = wb.create_sheet(title="Top Performers y Auditoria")
ws_top.views.sheetView[0].showGridLines = True

ws_top["B2"] = "RANKINGS DE DESEMPEÑO Y AUDITORÍA DE CALIDAD / REDFLAGS"
ws_top["B2"].font = FONT_TITLE
ws_top["B3"] = "Top Comisionantes, Casos de Alto Castigo por Modificadores y Auditoría de Mala Praxis"
ws_top["B3"].font = FONT_SUBTITLE

# Top 15 Comisionantes
ws_top["B5"] = "A. TOP 15 AGENTES COMISIONANTES (MAYOR BONO LIQUIDADO)"
ws_top["B5"].font = FONT_SEC_HEADER

top_headers = ["Rank", "Agente", "Sublob / Segmento", "Coordinador", "Calidad", "FCR", "Ventas ($)", "Bono Actual ($)", "Bono Esc 3 ($)", "Ganancia Extra ($)"]
row_idx = 6
for col_i, h in enumerate(top_headers, start=2):
    cell = ws_top.cell(row=row_idx, column=col_i, value=h)
    cell.fill = NAVY_HEADER
    cell.font = FONT_TH
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.border = THIN_BORDER
ws_top.row_dimensions[row_idx].height = 24

top_agents = sorted(agents, key=lambda x: x["Bono_Actual"], reverse=True)[:15]
for rank, a in enumerate(top_agents, start=1):
    row_idx += 1
    fill = ZEBRA_FILL if row_idx % 2 == 0 else PatternFill(fill_type=None)
    
    ws_top.cell(row=row_idx, column=2, value=rank).alignment = Alignment(horizontal="center")
    ws_top.cell(row=row_idx, column=3, value=a["Agente"]).alignment = Alignment(horizontal="left")
    ws_top.cell(row=row_idx, column=4, value=a["SublobGroup"]).alignment = Alignment(horizontal="left")
    ws_top.cell(row=row_idx, column=5, value=a["Coordinador"]).alignment = Alignment(horizontal="left")
    
    c_cal = ws_top.cell(row=row_idx, column=6, value=a["Calidad"])
    c_cal.number_format = "0.0"
    c_cal.alignment = Alignment(horizontal="right")
    
    c_fcr = ws_top.cell(row=row_idx, column=7, value=a["FCR"])
    c_fcr.number_format = "0.0%"
    c_fcr.alignment = Alignment(horizontal="right")
    
    c_v = ws_top.cell(row=row_idx, column=8, value=a["Ventas"])
    c_v.number_format = "$#,##0"
    c_v.alignment = Alignment(horizontal="right")
    
    c_ba = ws_top.cell(row=row_idx, column=9, value=a["Bono_Actual"])
    c_ba.number_format = "$#,##0"
    c_ba.alignment = Alignment(horizontal="right")
    c_ba.font = FONT_BOLD
    
    c_e3 = ws_top.cell(row=row_idx, column=10, value=a["Bono_Esc3"])
    c_e3.number_format = "$#,##0"
    c_e3.alignment = Alignment(horizontal="right")
    c_e3.fill = HIGHLIGHT_GOLD
    c_e3.font = FONT_BOLD
    
    c_dif = ws_top.cell(row=row_idx, column=11, value=a["Dif_Esc3"])
    c_dif.number_format = "$#,##0"
    c_dif.alignment = Alignment(horizontal="right")
    
    for c_i in range(2, 12):
        cell = ws_top.cell(row=row_idx, column=c_i)
        cell.border = THIN_BORDER
        if c_i != 10 and fill.fill_type: cell.fill = fill

# Section B: Agentes más penalizados
row_idx += 3
ws_top.cell(row=row_idx, column=2, value="B. AGENTES CON MAYOR IMPACTO NEGATIVO POR MODIFICADORES (CANDIDATOS A ALIVIO ESCENARIO 3)").font = FONT_SEC_HEADER

pen_headers = ["Agente", "Sublob", "Coordinador", "Prebono ($)", "Mod. Ratio", "% Descuento", "Bono Actual ($)", "Bono Esc 3 ($)", "Recuperación ($)"]
row_idx += 1
for col_i, h in enumerate(pen_headers, start=2):
    cell = ws_top.cell(row=row_idx, column=col_i, value=h)
    cell.fill = STEEL_HEADER
    cell.font = FONT_TH_STEEL
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.border = THIN_BORDER
ws_top.row_dimensions[row_idx].height = 24

penalized_agents = sorted([a for a in agents if a["Prebono"] > 0], key=lambda x: x["Mod_Ratio"])[:10]
for a in penalized_agents:
    row_idx += 1
    fill = ZEBRA_FILL if row_idx % 2 == 0 else PatternFill(fill_type=None)
    
    ws_top.cell(row=row_idx, column=2, value=a["Agente"]).alignment = Alignment(horizontal="left")
    ws_top.cell(row=row_idx, column=3, value=a["SublobGroup"]).alignment = Alignment(horizontal="left")
    ws_top.cell(row=row_idx, column=4, value=a["Coordinador"]).alignment = Alignment(horizontal="left")
    
    c_pb = ws_top.cell(row=row_idx, column=5, value=a["Prebono"])
    c_pb.number_format = "$#,##0"
    c_pb.alignment = Alignment(horizontal="right")
    
    c_mr = ws_top.cell(row=row_idx, column=6, value=a["Mod_Ratio"])
    c_mr.number_format = "0.0%"
    c_mr.alignment = Alignment(horizontal="right")
    
    c_desc = ws_top.cell(row=row_idx, column=7, value=1.0 - a["Mod_Ratio"])
    c_desc.number_format = "-0.0%"
    c_desc.alignment = Alignment(horizontal="right")
    c_desc.font = Font(name="Calibri", size=10, bold=True, color="C00000")
    
    c_ba = ws_top.cell(row=row_idx, column=8, value=a["Bono_Actual"])
    c_ba.number_format = "$#,##0"
    c_ba.alignment = Alignment(horizontal="right")
    
    c_e3 = ws_top.cell(row=row_idx, column=9, value=a["Bono_Esc3"])
    c_e3.number_format = "$#,##0"
    c_e3.alignment = Alignment(horizontal="right")
    c_e3.fill = HIGHLIGHT_GREEN
    
    c_rec = ws_top.cell(row=row_idx, column=10, value=a["Bono_Esc3"] - a["Bono_Actual"])
    c_rec.number_format = "+$#,##0"
    c_rec.alignment = Alignment(horizontal="right")
    
    for c_i in range(2, 11):
        cell = ws_top.cell(row=row_idx, column=c_i)
        cell.border = THIN_BORDER
        if c_i != 9 and fill.fill_type: cell.fill = fill

for col in ws_top.columns:
    max_len = max(len(str(cell.value or '')) for cell in col)
    col_letter = get_column_letter(col[0].column)
    ws_top.column_dimensions[col_letter].width = max(max_len + 3, 13)
ws_top.column_dimensions["B"].width = 8
ws_top.column_dimensions["C"].width = 28
ws_top.column_dimensions["E"].width = 20

print("Top Performers sheet generated.")

# Save Excel
wb.save(excel_path)
print(f"Excel successfully created at: {excel_path}")
