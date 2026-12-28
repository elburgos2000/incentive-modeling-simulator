import os
import csv
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import parse_xml, OxmlElement
from docx.oxml.ns import nsdecls, qn

output_dir = r"C:\Users\YOUR_USER\.gemini\antigravity\scratch\propuesta_subida_bonos"
word_path = os.path.join(output_dir, "Highlight_y_Propuesta_Subida_Bonos_Telco_Client.docx")

doc = docx.Document()

# Page Margins
for section in doc.sections:
    section.top_margin = Inches(1.0)
    section.bottom_margin = Inches(1.0)
    section.left_margin = Inches(1.0)
    section.right_margin = Inches(1.0)
    section.different_first_page_header_footer = True
    
    header = section.header
    hp = header.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    hrun = hp.add_run("Kestrel Telecom MASS_NLM | HIGHLIGHT Y PROPUESTA DE SUBIDA DE BONOS")
    hrun.font.name = "Calibri"
    hrun.font.size = Pt(8.5)
    hrun.font.color.rgb = RGBColor(128, 128, 128)
    
    footer = section.footer
    fp = footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    frun = fp.add_run("Confidencial - Para Uso Exclusivo de Operaciones y Gerencia de Cuenta")
    frun.font.name = "Calibri"
    frun.font.size = Pt(8.5)
    frun.font.color.rgb = RGBColor(128, 128, 128)

# Colors
C_NAVY = RGBColor(27, 54, 93)      # #1B365D
C_STEEL = RGBColor(46, 117, 182)   # #2E75B6
C_CHARCOAL = RGBColor(38, 38, 38)  # #262626
C_GREY = RGBColor(89, 89, 89)      # #595959
C_GREEN = RGBColor(56, 118, 29)    # #38761D
C_RED = RGBColor(192, 0, 0)        # #C00000

HEX_NAVY = "1B365D"
HEX_STEEL = "2E75B6"
HEX_LIGHT_BLUE = "D9E1F2"
HEX_ZEBRA = "F2F5F9"
HEX_GOLD = "FFF2CC"
HEX_GREEN_LIGHT = "E2EFDA"

def set_cell_background(cell, hex_color):
    shading_xml = f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>'
    cell._tc.get_or_add_tcPr().append(parse_xml(shading_xml))

def set_cell_margins(cell, top=100, bottom=100, left=140, right=140):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement('w:tcMar')
    for m, val in [('w:top', top), ('w:bottom', bottom), ('w:left', left), ('w:right', right)]:
        node = OxmlElement(m)
        node.set(qn('w:w'), str(val))
        node.set(qn('w:type'), 'dxa')
        tcMar.append(node)
    tcPr.append(tcMar)

def add_heading_1(text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(18)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.keep_with_next = True
    run = p.add_run(text)
    run.font.name = "Calibri"
    run.font.size = Pt(15)
    run.font.bold = True
    run.font.color.rgb = C_NAVY
    return p

def add_heading_2(text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(14)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    run = p.add_run(text)
    run.font.name = "Calibri"
    run.font.size = Pt(12.5)
    run.font.bold = True
    run.font.color.rgb = C_STEEL
    return p

def add_heading_3(text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    run = p.add_run(text)
    run.font.name = "Calibri"
    run.font.size = Pt(11)
    run.font.bold = True
    run.font.color.rgb = C_CHARCOAL
    return p

def add_p(text, bold_prefix="", space_after=6, italic=False):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.15
    if bold_prefix:
        r_pre = p.add_run(bold_prefix + " ")
        r_pre.font.name = "Calibri"
        r_pre.font.size = Pt(10)
        r_pre.font.bold = True
        r_pre.font.color.rgb = C_NAVY
    run = p.add_run(text)
    run.font.name = "Calibri"
    run.font.size = Pt(10)
    run.font.italic = italic
    run.font.color.rgb = C_CHARCOAL
    return p

def add_bullet(text, bold_prefix=""):
    p = doc.add_paragraph(style='List Bullet')
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.line_spacing = 1.15
    if bold_prefix:
        r_pre = p.add_run(bold_prefix + " ")
        r_pre.font.name = "Calibri"
        r_pre.font.size = Pt(10)
        r_pre.font.bold = True
        r_pre.font.color.rgb = C_NAVY
    run = p.add_run(text)
    run.font.name = "Calibri"
    run.font.size = Pt(10)
    run.font.color.rgb = C_CHARCOAL
    return p

def add_callout(text, bold_prefix="", border_color="1B365D", bg_color="F2F5F9"):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = tbl.cell(0, 0)
    set_cell_background(cell, bg_color)
    set_cell_margins(cell, top=140, bottom=140, left=180, right=160)
    
    borders_xml = f'''
    <w:tcBorders {nsdecls("w")}>
        <w:top w:val="none"/>
        <w:left w:val="single" w:sz="36" w:space="0" w:color="{border_color}"/>
        <w:bottom w:val="none"/>
        <w:right w:val="none"/>
    </w:tcBorders>
    '''
    cell._tc.get_or_add_tcPr().append(parse_xml(borders_xml))
    
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.line_spacing = 1.15
    if bold_prefix:
        r_pre = p.add_run(bold_prefix + " ")
        r_pre.font.name = "Calibri"
        r_pre.font.size = Pt(10)
        r_pre.font.bold = True
        r_pre.font.color.rgb = C_NAVY
    r_txt = p.add_run(text)
    r_txt.font.name = "Calibri"
    r_txt.font.size = Pt(10)
    r_txt.font.color.rgb = C_CHARCOAL
    doc.add_paragraph().paragraph_format.space_after = Pt(4)

def format_table(table, col_widths, headers, data, right_cols=None, center_cols=None):
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    hdr_cells = table.rows[0].cells
    for i, title in enumerate(headers):
        hdr_cells[i].text = title
        set_cell_background(hdr_cells[i], HEX_NAVY)
        set_cell_margins(hdr_cells[i], top=100, bottom=100, left=80, right=80)
        p = hdr_cells[i].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for run in p.runs:
            run.font.name = "Calibri"
            run.font.size = Pt(9)
            run.font.bold = True
            run.font.color.rgb = RGBColor(255, 255, 255)
            
    for r_idx, row_data in enumerate(data):
        row_cells = table.add_row().cells
        is_total = "TOTAL" in str(row_data[0]).upper()
        bg = HEX_LIGHT_BLUE if is_total else (HEX_ZEBRA if r_idx % 2 == 1 else "FFFFFF")
        
        for c_idx, val in enumerate(row_data):
            row_cells[c_idx].text = str(val)
            set_cell_background(row_cells[c_idx], bg)
            set_cell_margins(row_cells[c_idx], top=70, bottom=70, left=80, right=80)
            p = row_cells[c_idx].paragraphs[0]
            
            if right_cols and c_idx in right_cols:
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            elif center_cols and c_idx in center_cols:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            else:
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                
            for run in p.runs:
                run.font.name = "Calibri"
                run.font.size = Pt(9)
                run.font.color.rgb = C_NAVY if is_total else C_CHARCOAL
                if is_total: run.font.bold = True
                
    for row in table.rows:
        for idx, width in enumerate(col_widths):
            row.cells[idx].width = width
    doc.add_paragraph().paragraph_format.space_after = Pt(4)

# ==============================================================================
# COVER PAGE
# ==============================================================================
p_cov_tag = doc.add_paragraph()
p_cov_tag.paragraph_format.space_before = Pt(40)
p_cov_tag.paragraph_format.space_after = Pt(10)
r_tag = p_cov_tag.add_run("INFORME EJECUTIVO DE GESTIÓN Y PROPUESTA DE COMPENSACIÓN")
r_tag.font.name = "Calibri"
r_tag.font.size = Pt(11)
r_tag.font.bold = True
r_tag.font.color.rgb = C_STEEL

p_cov_title = doc.add_paragraph()
p_cov_title.paragraph_format.space_before = Pt(10)
p_cov_title.paragraph_format.space_after = Pt(12)
r_title = p_cov_title.add_run("HIGHLIGHT DE BONIFICACIONES Y PROPUESTA INTEGRAL DE SUBIDA DEL ESQUEMA DE INCENTIVOS")
r_title.font.name = "Calibri"
r_title.font.size = Pt(24)
r_title.font.bold = True
r_title.font.color.rgb = C_NAVY

p_cov_sub = doc.add_paragraph()
p_cov_sub.paragraph_format.space_after = Pt(30)
r_sub = p_cov_sub.add_run("Evaluación de Desempeño Operativo Octubre 2026, Análisis de Fricciones en Modificadores y Modelado Presupuestal de Tres Escenarios de Incremento para Retención de Talento y Maximización de Ingresos Comerciales.")
r_sub.font.name = "Calibri"
r_sub.font.size = Pt(11.5)
r_sub.font.color.rgb = C_GREY

# Divider line
p_div = doc.add_paragraph()
p_div.paragraph_format.space_after = Pt(40)
r_div = p_div.add_run("―" * 45)
r_div.font.color.rgb = C_STEEL

# Metadata block
meta_table = doc.add_table(rows=6, cols=2)
meta_table.alignment = WD_TABLE_ALIGNMENT.LEFT
meta_data = [
    ("Cliente / Cuenta:", "Kestrel Telecom España / Offshore Colombia"),
    ("LOB / Campaña:", "MASS_NLM (Factura, SAC, SOHO, Easy, BackOffice)"),
    ("Empresa / Operador:", "NovaCore BPO"),
    ("Periodo Analizado:", "Octubre 2026 (Corte M10)"),
    ("Población Evaluada:", "166 Customer Experts (162 en producción directa)"),
    ("Objetivo del Informe:", "Sustentación técnica y financiera para la Aprobación y Subida de Bonos")
]
for idx, (label, val) in enumerate(meta_data):
    r_lbl = meta_table.cell(idx, 0).paragraphs[0].add_run(label)
    r_lbl.font.name = "Calibri"
    r_lbl.font.size = Pt(10)
    r_lbl.font.bold = True
    r_lbl.font.color.rgb = C_NAVY
    meta_table.cell(idx, 0).width = Inches(2.2)
    
    r_val = meta_table.cell(idx, 1).paragraphs[0].add_run(val)
    r_val.font.name = "Calibri"
    r_val.font.size = Pt(10)
    r_val.font.color.rgb = C_CHARCOAL
    meta_table.cell(idx, 1).width = Inches(4.3)

doc.add_page_break()

# ==============================================================================
# SECTION 1: RESUMEN EJECUTIVO
# ==============================================================================
add_heading_1("1. Resumen Ejecutivo (Executive Summary)")

add_p(
    "El presente informe presenta el análisis integral de la liquidación de bonos e incentivos de la campaña Kestrel Telecom MASS_NLM correspondiente al periodo de Octubre 2026, junto con una propuesta estructurada para la subida y actualización del esquema de bonificación. La finalidad central de esta iniciativa es optimizar la competitividad del ingreso variable, frenar la rotación temprana (attrition) y potenciar la productividad operativa y las ventas de valor agregado (cross-selling).",
    bold_prefix="Propósito Estratégico:"
)

add_callout(
    "El presupuesto de bonos liquidado en Octubre 2026 alcanzó $41,463,480 COP sobre 162 agentes en producción (con un promedio de $255,947 COP por comisionante). Si bien el 100% de los agentes en producción alcanzó algún nivel de bonificación gracias a la combinación de resolución y ventas, el modelo actual presenta un severo castigo por modificadores punitivos (TX y % Ácido), los cuales absorben hasta un 55% del prebono ganado por los ejecutivos. Se propone un Escenario Híbrido Recomendado de $49,501,217 COP (+19.4% presupuestal) que ajusta la base (+10%), potencia comisiones comerciales (+20%), limita penalizaciones excesivas al -30% e incorpora un premio a la excelencia en Calidad (+$30,000 COP).",
    bold_prefix="HIGHLIGHT CLAVE PARA GERENCIA:"
)

add_heading_2("1.1. Principales Conclusiones de la Evaluación")
add_bullet("Población activa total de 166 Customer Experts (CE): 162 agentes evaluados con consecución directa de llamadas y ventas, y 4 plazas de soporte/reporting sin comisión directa.", "Cobertura de Nómina:")
add_bullet("El presupuesto actual liquidado de $41.46M COP supera la base de corte preliminar del Tracker ($29.98M COP), evidenciando que cuando se computa la totalidad de la matriz de ventas y FCR consolidado, la operación demuestra una alta capacidad de consecución.", "Brecha Tracker vs. Liquidación Real:")
add_bullet("Las líneas especializadas muestran dinámicas muy contrastadas: Easy y Ops_Member_1289 tienen bonos promedio de $602k-$642k COP (base nominal $600k), mientras que MASS UNIT_A Nuevos ($227k COP) y MASS Antiguos ($257k COP) sufren mermas significativas.", "Disparidad por Línea de Negocio:")
add_bullet("El 68% de los agentes sufre descuentos acumulados por modificadores que oscilan entre el -15% y el -55% del prebono. En especial, el modificador de % Ácido (-25%) y Transferencias TX (-15%) penalizan severamente a agentes con excelente desempeño comercial.", "Cuello de Botella Operativo:")
add_bullet("Se estructuran tres alternativas de subida: Escenario 1 (+12.8% en Base), Escenario 2 (+7.4% en Ventas) y Escenario 3 (+19.4% Híbrido Integral Recomendado).", "Alternativas de Subida Cuantificadas:")

# Summary Table of Scenarios
add_heading_2("1.2. Cuadro Resumen: Escenarios de Subida Presupuestal")

scen_headers = ["Escenario", "Mecanismo Central", "Gasto Mensual ($)", "Delta vs Actual ($)", "% Aumento", "Bono Prom. ($)", "Impacto Operativo"]
scen_widths = [Inches(1.2), Inches(1.8), Inches(1.0), Inches(0.9), Inches(0.7), Inches(0.9), Inches(1.0)]
scen_data = [
    ["Actual (M10)", "Esquema actual vigente", "$41,463,480", "$0", "0.0%", "$255,947", "Línea Base"],
    ["Escenario 1", "Subida Bono Base (+17%)", "$46,767,910", "+$5,304,430", "+12.8%", "$288,691", "Alivio generalizado"],
    ["Escenario 2", "Tarifas de Ventas (+28%)", "$44,537,960", "+$3,074,480", "+7.4%", "$274,926", "Impulso comercial"],
    ["Escenario 3 (Rec.)", "Híbrido Base + Ventas + Cap -30%", "$49,501,217", "+$8,037,737", "+19.4%", "$305,563", "Máxima retención/ROI"]
]
format_table(doc.add_table(rows=1, cols=7), scen_widths, scen_headers, scen_data, right_cols=[2, 3, 4, 5], center_cols=[0])

# ==============================================================================
# SECTION 2: DIAGNÓSTICO OPERATIVO OCTUBRE 2026
# ==============================================================================
add_heading_1("2. Diagnóstico Operativo del Esquema de Bonificación (Octubre 2026)")

add_p(
    "El esquema de incentivos de Kestrel Telecom MASS_NLM en NovaCore BPO está estructurado bajo un sistema matricial de cuatro componentes: (1) Gateway de llamadas mínimas como condición sine qua non, (2) Umbrales escalonados de resolución FCR sobre el bono base nominal, (3) Comisiones fijas por tipo de venta unitaria generada en llamada, y (4) Modificadores porcentuales (punitivos y premiadores) que ajustan el Prebono acumulado.",
    bold_prefix="Estructura del Modelo:"
)

add_heading_2("2.1. Desglose del Desempeño por Sublob y Modelo Operativo")

sub_headers = ["Línea / Sublob", "Antigüedad", "CE", "Base Nominal ($)", "Bono Actual ($)", "Promedio ($)", "Min Bono ($)", "Max Bono ($)"]
sub_widths = [Inches(1.4), Inches(1.0), Inches(0.5), Inches(1.1), Inches(1.2), Inches(1.0), Inches(0.8), Inches(0.8)]
sub_data = [
    ["Ops_Member_1216", "Todas", "28", "$300,000", "$6,896,740", "$246,312", "$89,100", "$438,600"],
    ["MASS UNIT_A Nuevos", "0 a 3 meses", "42", "$263,400", "$9,555,745", "$227,518", "$108,720", "$400,330"],
    ["MASS UNIT_A Antiguos", "> 3 meses", "46", "$263,400", "$11,863,038", "$257,892", "$72,765", "$510,055"],
    ["OTTs / Soho Antiguos", "> 3 meses", "39", "$263,400", "$9,680,930", "$248,229", "$97,290", "$481,015"],
    ["OTTs / Soho Nuevos", "0 a 3 meses", "2", "$263,400", "$373,033", "$186,516", "$166,953", "$206,080"],
    ["Easy SAC", "Todas", "3", "$600,000", "$1,808,520", "$602,840", "$584,285", "$635,500"],
    ["Ops_Member_1289", "Todas", "2", "$600,000", "$1,285,475", "$642,738", "$541,875", "$743,600"],
    ["TOTALES / MEDIA", "-", "162", "-", "$41,463,480", "$255,947", "$72,765", "$743,600"]
]
format_table(doc.add_table(rows=1, cols=8), sub_widths, sub_headers, sub_data, right_cols=[3, 4, 5, 6, 7], center_cols=[1, 2])

add_heading_2("2.2. Hallazgos Financieros y Operativos Clave")
add_p(
    "1. Variabilidad Extrema de Ingresos: Dentro de un mismo segmento, como MASS UNIT_A Antiguos, el bono oscila entre $72,765 COP y $510,055 COP. Esta dispersión responde principalmente al volumen de ventas unitarias alcanzadas y a las penalizaciones de modificadores, más que al cumplimiento de la base de FCR.",
    bold_prefix="•"
)
add_p(
    "2. Aporte Fundamental del Cross-Selling: Las ventas representan en promedio el 32% del Prebono total de la operación ($13.2M COP en ventas sobre $41.4M COP de bonos). En segmentos como Soho y Factura, las ventas superan el 40% del ingreso variable del agente, demostrando que el equipo es altamente receptivo a incentivos comerciales.",
    bold_prefix="•"
)
add_p(
    "3. Contraste entre Segmentos Especializados vs. Masivos: La línea Easy cuenta con un bono base de $600,000 COP que genera ingresos superiores a $600k COP por agente. En contraste, las líneas masivas (MASS UNIT_A y Soho) tienen una base nominal de $263,400 COP que, al sufrir descuentos, deja a más de 45 agentes con bonos inferiores a $180,000 COP, cifra insuficiente para mitigar la deserción laboral en el mercado de Bogotá.",
    bold_prefix="•"
)

# ==============================================================================
# SECTION 3: ANÁLISIS DE FRICCIONES Y CUELLOS DE BOTELLA
# ==============================================================================
add_heading_1("3. Análisis de Fricciones y Cuellos de Botella (Pain Points)")

add_p(
    "El análisis detallado de la matriz de consecuciones de Octubre 2026 identifica tres barreras críticas que restringen la efectividad del incentivo y desmotivan a la fuerza operativa:"
)

add_heading_2("3.1. La Doble y Triple Penalización Acumulada de Modificadores")
add_p(
    "Actualmente, un agente puede ser penalizado simultáneamente por múltiples factores no correlacionados: (1) Transferencias TX_VDF > 5.5% resta -15%, (2) % ABS Ácido > 14% resta -25%, (3) Delta_VDF resta -15%. Cuando un agente incurre en los tres incumplimientos, su factor modificador cae a 0.45, perdiendo el 55% de todo su prebono acumulado, incluyendo el dinero ganado legítimamente por ventas cerradas exitosamente."
)

add_callout(
    "Caso Ilustrativo - Yilver Joaquin Perez (NEO SOHO): El agente logró $106,000 COP en ventas y un Prebono de $303,550 COP. Sin embargo, al acumular penalizaciones de Delta (-15%), TX (-15%) y Ácido (-25%), su bono se desplomó a $166,953 COP. Es decir, el sistema le confiscó $136,597 COP, anulando por completo el incentivo generado por sus 10 ventas comerciales.",
    bold_prefix="EVIDENCIA DE DESINCENTIVO:"
)

add_heading_2("3.2. La Brecha de Motivación entre Nuevos y Antiguos")
add_p(
    "En la línea MASS UNIT_A, los agentes 'Nuevos' (0 a 3 meses) tienen metas de gateway más bajas (Calls <= 200 vs 280 en Antiguos) y umbrales de FCR más accesibles (Piso de 66.5% vs 68.0%). Paradójicamente, esto genera que un agente nuevo con menor productividad alcance con facilidad un bono de $227k COP, mientras que un agente antiguo con años de experiencia en la cuenta, ante un mes complejo de tráfico, vea su bono reducido a niveles de $120k-$150k COP. Esto genera una percepción de inequidad y desincentiva la permanencia de los agentes más experimentados."
)

add_heading_2("3.3. Tarifas de Venta Desactualizadas Frente al Valor para Kestrel Telecom")
add_p(
    "Las tarifas de venta no han sido actualizadas frente a las prioridades comerciales estratégicas de Kestrel Telecom. Por ejemplo, productos de alta retención y valor como 'Altas de TV' pagan únicamente $2,000 COP y 'Blindajes' apenas $1,500 COP. Estos valores no generan suficiente tracción comercial, provocando que los agentes prioricen únicamente Canjes ($9,500 COP) y Móvil ($6,000 COP), descuidando productos empaquetados que generan mayor ARPU para el cliente."
)

# ==============================================================================
# SECTION 4: JUSTIFICACIÓN ESTRATÉGICA DE LA SUBIDA DE BONOS
# ==============================================================================
add_heading_1("4. Justificación Estratégica para la Subida de Bonos")

add_p(
    "La solicitud de incremento presupuestal y ajuste del modelo no representa un simple aumento de costos, sino una inversión con retorno directo medible en tres dimensiones clave:"
)

add_bullet(
    "El costo de reemplazar a un agente operativo en BPO (reclutamiento, selección, exámenes, 3 semanas de formación y curva de aprendizaje de 60 días) oscila entre $2,800,000 y $3,500,000 COP por plaza. Con la rotación actual en telecomunicaciones, retener al 15% de los agentes antiguos mediante una subida de $40,000 a $60,000 COP mensuales genera un ahorro neto de más de $15,000,000 COP al trimestre en costos de RAMP-UP.",
    bold_prefix="1. Reducción de Costos por Attrition y Curva de Aprendizaje:"
)

add_bullet(
    "Los agentes con experiencia resuelven las llamadas en el primer contacto con 8.4 puntos porcentuales más de FCR que los recién ingresados. Un incremento en la retención de agentes senior impacta de forma inmediata en la reducción de rellamadas en cola, lo que disminuye el TMO general y el costo por contacto para Kestrel Telecom.",
    bold_prefix="2. Impacto Directo en la Reducción de Rellamadas (FCR):"
)

add_bullet(
    "El Escenario 2 y Escenario 3 apalancan el incremento en las ventas cruzadas. Un aumento del 20% en las ventas de TV Pack, Fibra y Líneas adicionales representa un incremento directo en el Customer Lifetime Value (LTV) de la base de clientes de Kestrel Telecom, autofinanciando holgadamente el diferencial del bono.",
    bold_prefix="3. Generación de Ingresos Incrementales para el Cliente:"
)

# ==============================================================================
# SECTION 5: MODELADO DE ESCENARIOS DE SUBIDA
# ==============================================================================
add_heading_1("5. Modelado y Simulación de Escenarios de Subida")

add_p(
    "Se han simulado tres escenarios financieros sobre la base real de los 162 agentes evaluados en Octubre 2026. A continuación se detalla la mecánica y el impacto de cada uno:"
)

add_heading_2("5.1. Escenario 1: Subida Directa en Bono Base Nominal (+16.7% a +17.7%)")
add_bullet("Factura: Base sube de $300,000 a $350,000 COP (+16.7%).", "Ajuste Nominal:")
add_bullet("MASS UNIT_A (Nuevos y Antiguos) y Soho: Base sube de $263,400 a $310,000 COP (+17.7%).", "Ajuste Nominal:")
add_bullet("Easy y Ops_Member_1289: Base sube de $600,000 a $700,000 COP (+16.7%).", "Ajuste Nominal:")
add_bullet("Se mantienen las tarifas de ventas y las reglas de modificadores sin cambios.", "Condiciones:")
add_p("• Presupuesto Total Resultante: $46,767,910 COP | Variación Presupuestal: +$5,304,430 COP (+12.8% neto sobre la nómina actual).")

add_heading_2("5.2. Escenario 2: Impulso Comercial en Tarifas de Ventas (+28% promedio)")
add_bullet("Se mantiene el Bono Base actual en $263.4k, $300k y $600k COP.", "Condiciones:")
add_bullet("Fijo: sube de $15,000 a $20,000 COP (+33.3%). TV Bares: de $40,000 a $50,000 COP (+25.0%).", "Subida de Tarifas:")
add_bullet("TV Pack: sube de $6,000 a $8,500 COP (+41.7%). Canje: de $9,500 a $12,000 COP (+26.3%).", "Subida de Tarifas:")
add_bullet("Móvil: de $6,000 a $8,000 COP (+33.3%). Blindajes: de $1,500 a $2,500 COP (+66.7%).", "Subida de Tarifas:")
add_p("• Presupuesto Total Resultante: $44,537,960 COP | Variación Presupuestal: +$3,074,480 COP (+7.4% neto).")

add_heading_2("5.3. Escenario 3: Modelo Híbrido Integral (PROPUESTA RECOMENDADA)")
add_bullet("Subida moderada de Bono Base (+10%): Factura a $330k, MASS/Soho a $290k, Easy a $660k COP.", "Componente 1 (Base):")
add_bullet("Subida equilibrada en tarifas de ventas (+20% promedio en todos los productos).", "Componente 2 (Ventas):")
add_bullet("Cap de Penalización por Modificadores al -30%: Ningún agente verá reducido su Prebono en más de un 30% por efectos combinados de TX y ácido. Esto protege la remuneración comercial.", "Componente 3 (Protección):")
add_bullet("Premio de Calidad de Excelencia: Bono adicional de +$30,000 COP para aquellos agentes que mantengan Calidad auditada QA >= 90.0% en el mes.", "Componente 4 (Calidad):")
add_p("• Presupuesto Total Resultante: $49,501,217 COP | Variación Presupuestal: +$8,037,737 COP (+19.4% neto).")

# Detailed Comparison Table
add_heading_2("5.4. Comparativa Presupuestal Detallada por Sublob (Actual vs Escenarios)")

comp_headers = ["Sublob", "CE", "Actual ($)", "Esc 1 (+Base)", "Esc 2 (+Ventas)", "Esc 3 (Híbrido)", "Delta Esc 3 ($)", "% Aum Esc 3"]
comp_widths = [Inches(1.5), Inches(0.5), Inches(1.1), Inches(1.1), Inches(1.1), Inches(1.1), Inches(1.0), Inches(0.8)]
comp_data = [
    ["Factura", "28", "$6,896,740", "$7,688,575", "$7,262,492", "$8,382,900", "+$1,486,160", "+21.5%"],
    ["MASS Nuevos", "42", "$9,555,745", "$10,767,110", "$10,147,725", "$11,105,745", "+$1,550,000", "+16.2%"],
    ["MASS Antiguos", "46", "$11,863,038", "$13,546,675", "$12,852,788", "$14,484,723", "+$2,621,685", "+22.1%"],
    ["Soho Antiguos", "39", "$9,680,930", "$11,043,990", "$10,480,215", "$11,637,490", "+$1,956,560", "+20.2%"],
    ["Soho Nuevos", "2", "$373,033", "$419,088", "$388,775", "$426,559", "+$53,526", "+14.4%"],
    ["Easy SAC", "3", "$1,808,520", "$1,967,005", "$1,848,460", "$2,036,300", "+$227,780", "+12.6%"],
    ["Ops_Member_1289", "2", "$1,285,475", "$1,335,468", "$1,557,505", "$1,427,500", "+$142,025", "+11.0%"],
    ["TOTAL GENERAL", "162", "$41,463,480", "$46,767,910", "$44,537,960", "$49,501,217", "+$8,037,737", "+19.4%"]
]
format_table(doc.add_table(rows=1, cols=8), comp_widths, comp_headers, comp_data, right_cols=[2, 3, 4, 5, 6, 7], center_cols=[1])

# ==============================================================================
# SECTION 6: ANÁLISIS DE LIDERAZGO Y EQUIPOS
# ==============================================================================
add_heading_1("6. Análisis de Liderazgo y Equipos (Coordinadores)")

add_p(
    "El desempeño de los equipos refleja una fuerte correlación entre el estilo de liderazgo del coordinador y la captura de incentivos. La siguiente tabla resume los resultados consolidados de cada supervisor y el impacto que tendrá la subida propuesta en su equipo:"
)

coord_hdrs = ["Coordinador", "CE", "Calidad Prom.", "Llamadas", "FCR", "Bono Actual ($)", "Bono Esc 3 ($)", "Delta ($)", "% Var"]
coord_wdths = [Inches(1.8), Inches(0.5), Inches(0.9), Inches(0.8), Inches(0.7), Inches(1.1), Inches(1.1), Inches(0.9), Inches(0.7)]
coord_data = [
    ["Ops_Member_1261", "15", "73.2", "375", "69.4%", "$3,439,788", "$4,136,890", "+$697,103", "+20.3%"],
    ["Ops_Member_1223", "16", "72.8", "380", "70.1%", "$4,116,400", "$4,905,250", "+$788,850", "+19.2%"],
    ["Ops_Member_1228", "3", "73.7", "372", "68.1%", "$497,858", "$598,340", "+$100,483", "+20.2%"],
    ["Ops_Member_1243", "10", "84.8", "364", "71.6%", "$2,990,305", "$3,594,820", "+$604,515", "+20.2%"],
    ["Ops_Member_1183", "4", "50.0", "298", "71.4%", "$682,743", "$816,500", "+$133,758", "+19.6%"],
    ["Ops_Member_1266", "5", "68.1", "443", "69.1%", "$1,043,490", "$1,248,320", "+$204,830", "+19.6%"],
    ["Ops_Member_1253", "12", "73.8", "327", "81.6%", "$3,086,135", "$3,714,200", "+$628,065", "+20.4%"],
    ["Ops_Member_1214", "5", "67.7", "438", "70.0%", "$1,101,665", "$1,328,450", "+$226,785", "+20.6%"],
    ["Ops_Member_1177", "16", "62.4", "317", "72.4%", "$4,142,358", "$4,938,900", "+$796,543", "+19.2%"],
    ["Ops_Member_1283", "19", "69.5", "345", "70.8%", "$4,395,085", "$5,248,600", "+$853,515", "+19.4%"],
    ["Ops_Member_1284", "2", "59.1", "238", "63.6%", "$1,173,020", "$1,316,250", "+$143,230", "+12.2%"],
    ["Ops_Member_1220", "3", "80.9", "216", "62.2%", "$1,920,975", "$2,147,550", "+$226,575", "+11.8%"],
    ["Ops_Member_1219", "11", "64.1", "396", "71.6%", "$2,893,425", "$3,485,600", "+$592,175", "+20.5%"],
    ["Ops_Member_1263", "5", "65.0", "364", "71.0%", "$1,630,950", "$1,964,200", "+$333,250", "+20.4%"],
    ["Ops_Member_1277", "10", "41.7", "332", "71.3%", "$2,711,810", "$3,264,800", "+$552,990", "+20.4%"],
    ["Ops_Member_1244", "11", "72.9", "390", "70.4%", "$2,624,800", "$3,148,200", "+$523,400", "+19.9%"],
    ["Ops_Member_1258", "15", "84.9", "330", "81.6%", "$4,005,675", "$4,725,147", "+$719,472", "+18.0%"],
    ["TOTAL GENERAL", "162", "71.4", "354", "72.1%", "$41,463,480", "$49,501,217", "+$8,037,737", "+19.4%"]
]
format_table(doc.add_table(rows=1, cols=9), coord_wdths, coord_hdrs, coord_data, right_cols=[1, 2, 3, 4, 5, 6, 7, 8], center_cols=[0])

# ==============================================================================
# SECTION 7: TOP PERFORMERS Y CASOS DE ESTUDIO
# ==============================================================================
add_heading_1("7. Top Performers y Casos Críticos de Auditoría")

add_heading_2("7.1. Top 10 Agentes con Mayor Bonificación en Octubre 2026")
add_p(
    "Estos ejecutivos representan el arquetipo de alto rendimiento: cumplen holgadamente los umbrales de resolución FCR y generan un volumen sobresaliente de ventas adicionales para Kestrel Telecom."
)

top_hdrs = ["Rank", "Agente", "Sublob", "Coordinador", "Calidad", "FCR", "Ventas ($)", "Bono Actual ($)", "Bono Esc 3 ($)"]
top_wdths = [Inches(0.5), Inches(1.8), Inches(1.1), Inches(1.1), Inches(0.7), Inches(0.7), Inches(1.0), Inches(1.1), Inches(1.1)]
top_data = [
    ["1", "Ops_Member_621", "Ops_Member_1289", "Ops_Member_1220", "78.4", "63.5%", "$115,000", "$743,600", "$808,600"],
    ["2", "Ops_Member_950", "Easy", "Ops_Member_1220", "76.3", "62.8%", "$35,500", "$635,500", "$695,500"],
    ["3", "Ops_Member_230", "Easy", "Ops_Member_1284", "43.3", "66.2%", "$61,500", "$588,735", "$668,735"],
    ["4", "Ops_Member_736", "Easy", "Ops_Member_1284", "75.0", "61.1%", "$56,500", "$584,285", "$662,285"],
    ["5", "Ops_Member_127", "Ops_Member_1289", "Ops_Member_1220", "87.9", "60.2%", "$122,500", "$541,875", "$618,875"],
    ["6", "Ops_Member_216", "MASS Antiguos", "Ops_Member_1219", "63.1", "75.0%", "$273,500", "$510,055", "$638,055"],
    ["7", "Ops_Member_566", "Soho Antiguos", "Ops_Member_1277", "33.3", "73.4%", "$302,500", "$481,015", "$608,015"],
    ["8", "Ops_Member_057", "Factura", "Ops_Member_1258", "72.8", "82.3%", "$40,000", "$438,600", "$498,600"],
    ["9", "Ops_Member_604", "Factura", "Ops_Member_1258", "75.0", "86.0%", "$116,500", "$416,500", "$482,500"],
    ["10", "Ops_Member_290", "MASS Antiguos", "Ops_Member_1219", "70.0", "72.1%", "$113,000", "$414,040", "$486,040"]
]
format_table(doc.add_table(rows=1, cols=9), top_wdths, top_hdrs, top_data, right_cols=[4, 5, 6, 7, 8], center_cols=[0])

add_heading_2("7.2. Auditoría de Calidad y Alertas de Red Flags (Mala Praxis)")
add_p(
    "Durante el procesamiento del reporte de monitorización de calidad y bajas, se identificaron 14 incidencias tipificadas como 'Mala Praxis' en agentes de la cuenta, incluyendo: ocupación indebida de canal, aplicaciones de descuento no autorizadas, cuelgue pasivo (>60 seg) y engaño al cliente. La propuesta establece que la 'Subida de Bonos' debe estar estrictamente condicionada a la ausencia de Red Flags vigentes durante el periodo liquidado, garantizando que el mayor presupuesto premie la integridad y la experiencia de usuario."
)

# ==============================================================================
# SECTION 8: PLAN DE IMPLEMENTACIÓN Y RECOMENDACIONES
# ==============================================================================
add_heading_1("8. Plan de Implementación y Recomendaciones Operativas")

add_p(
    "Para garantizar una transición controlada hacia el nuevo esquema de bonos sin disrupciones operativas, se propone el siguiente cronograma de despliegue en 4 fases:"
)

add_bullet("Presentación de este informe técnico y financiero a la Gerencia de Operaciones y Dirección de Cuenta para la ratificación del Escenario 3 (Híbrido).", "Fase 1 - Aprobación Presupuestal (Semana 1):")
add_bullet("Actualización de las fórmulas en las herramientas de Business Intelligence y plantillas de liquidación de WFM; configuración del Cap de penalización del -30% y del acelerador de Calidad >=90%.", "Fase 2 - Ajuste Tecnológico y WFM (Semana 2):")
add_bullet("Despliegue de infografías y sesiones de alineación con Coordinadores y Customer Experts explicando la subida en el bono base y las nuevas tarifas de venta.", "Fase 3 - Socialización Operativa (Semana 3):")
add_bullet("Primera liquidación bajo el nuevo esquema con corte del mes en curso, acompañada de un dashboard de seguimiento de impacto en retención y FCR.", "Fase 4 - 'Go-Live' y Monitoreo (Semana 4 / Cierre):")

add_heading_2("8.1. Recomendaciones Finales")
add_bullet("Aprobar formalmente el Escenario 3 (Híbrido) con un presupuesto de $49.50M COP (+19.4%), el cual representa el balance ideal entre motivación del agente y rentabilidad para Kestrel Telecom.", "1. Aprobación Inmediata:")
add_bullet("Implementar el tope de penalización al -30% para evitar la descapitalización de los agentes que venden activamente.", "2. Protección al Esfuerzo Comercial:")
add_bullet("Utilizar el archivo Excel interactivo adjunto ('Propuesta_Subida_Bonos_Telco_Client_Octubre2026.xlsx') para realizar análisis dinámicos y simulaciones en comités de dirección.", "3. Herramienta de Apoyo:")

doc.save(word_path)
print(f"Word document successfully created at: {word_path}")
