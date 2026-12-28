import csv
import json

files = [
    ("Factura", r"C:\Users\YOUR_USER\.gemini\antigravity\scratch\propuesta_subida_bonos\factura_data.csv"),
    ("MASS Nuevos", r"C:\Users\YOUR_USER\.gemini\antigravity\scratch\propuesta_subida_bonos\mass_nuevos.csv"),
    ("MASS Antiguos", r"C:\Users\YOUR_USER\.gemini\antigravity\scratch\propuesta_subida_bonos\mass_antiguos.csv"),
    ("Soho Antiguos", r"C:\Users\YOUR_USER\.gemini\antigravity\scratch\propuesta_subida_bonos\soho_antiguos.csv"),
    ("Soho Nuevos", r"C:\Users\YOUR_USER\.gemini\antigravity\scratch\propuesta_subida_bonos\soho_nuevos.csv"),
    ("Easy", r"C:\Users\YOUR_USER\.gemini\antigravity\scratch\propuesta_subida_bonos\easy.csv"),
    ("Ops_Member_1289", r"C:\Users\YOUR_USER\.gemini\antigravity\scratch\propuesta_subida_bonos\easy_bo.csv"),
]

def to_float(val):
    if not val or val.strip() in ['-', '', 'None']:
        return 0.0
    try:
        return float(val.replace(',', '').replace('$', '').strip())
    except:
        return 0.0

agents = []

for sublob_group, path in files:
    with open(path, "r", encoding="utf-8") as f:
        reader = list(csv.reader(f))
        header = None
        for r in reader:
            if not r or not any(r): continue
            clean_r = [c.strip() for c in r if c.strip() != '']
            if "Agente" in r:
                # normalize header
                header = [c.strip() for c in r]
                # if first col is empty, remove it
                if header[0] == '':
                    header = header[1:]
            elif header:
                # row data
                row = [c.strip() for c in r]
                if len(row) > len(header) and row[0] == '':
                    row = row[1:]
                
                # create dict
                row_dict = {}
                for idx, col in enumerate(header):
                    if idx < len(row):
                        row_dict[col] = row[idx]
                    else:
                        row_dict[col] = ""
                
                agente_nom = row_dict.get("Agente", "")
                if not agente_nom: continue
                
                idbms = row_dict.get("IDBMS", "")
                citrix = row_dict.get("Citrix", "")
                coord = row_dict.get("Coordinador", "")
                antig = row_dict.get("Antigüedad", "") or ("Nuevos" if "Nuevos" in sublob_group else "Antiguos")
                split = row_dict.get("Split", "")
                lob = row_dict.get("LOB", "MASS_NLM")
                sublob = row_dict.get("SUBLOB", sublob_group)
                calidad = to_float(row_dict.get("Calidad", ""))
                llamadas = to_float(row_dict.get("Llamadas Contestadas_VDF", ""))
                
                # FCR column
                fcr_val = 0.0
                for fcol in ["FCR7D_COLA FACTURA_VDF", "FCR7D_VDF", "FCR_COLA_Soho_VDF", "FCR__COLA_EASY_VDF"]:
                    if fcol in row_dict and row_dict[fcol]:
                        fcr_val = to_float(row_dict[fcol])
                        break
                
                delta = to_float(row_dict.get("Delta_VDF", ""))
                tx = to_float(row_dict.get("TX_VDF", ""))
                acido = to_float(row_dict.get("% ABS _Acido_VDF", ""))
                
                # Base bono
                gateway = to_float(row_dict.get("GATEWAY", "1"))
                parcial_esquema = to_float(row_dict.get("Parcial_Esquema", "")) or to_float(row_dict.get("Vlr_FCR7D_VDF", "")) or to_float(row_dict.get("Vlr_FCR__COLA_EASY_VDF", ""))
                ventas_total = to_float(row_dict.get("Ventas", ""))
                prebono = to_float(row_dict.get("Prebono", ""))
                bono_actual = to_float(row_dict.get("Bono", ""))
                
                # Compute Escenarios:
                # Base actual:
                if "Factura" in sublob_group:
                    base_actual_nom = 300000.0
                    base_esc1_nom = 350000.0 # +16.7%
                    base_esc3_nom = 330000.0 # +10.0%
                elif "Easy" in sublob_group:
                    base_actual_nom = 600000.0
                    base_esc1_nom = 700000.0 # +16.7%
                    base_esc3_nom = 660000.0 # +10.0%
                else: # MASS UNIT_A and Soho
                    base_actual_nom = 263400.0
                    base_esc1_nom = 310000.0 # +17.7%
                    base_esc3_nom = 290000.0 # +10.1%
                
                # Ratio achieved in base bono:
                ratio_base = parcial_esquema / base_actual_nom if base_actual_nom > 0 else 1.0
                
                # Escenario 1: Subida Bono Base
                parcial_esc1 = base_esc1_nom * ratio_base
                prebono_esc1 = parcial_esc1 + ventas_total
                # apply modifiers proportionally
                mod_ratio = bono_actual / prebono if prebono > 0 else 1.0
                bono_esc1 = prebono_esc1 * mod_ratio
                
                # Escenario 2: Subida de Ventas (+28% en comisiones por venta)
                ventas_esc2 = ventas_total * 1.28
                prebono_esc2 = parcial_esquema + ventas_esc2
                bono_esc2 = prebono_esc2 * mod_ratio
                
                # Escenario 3: Hibrido (Base +10%, Ventas +20%, Cap Modificadores a max -30%, Bono Calidad >=90% de 30,000)
                parcial_esc3 = base_esc3_nom * ratio_base
                ventas_esc3 = ventas_total * 1.20
                prebono_esc3 = parcial_esc3 + ventas_esc3
                # Modifiers cap: if mod_ratio < 0.70 (meaning penalty > 30%), cap it at 0.70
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
                    "Parcial_Esquema": parcial_esquema,
                    "Ventas": ventas_total,
                    "Prebono": prebono,
                    "Bono_Actual": bono_actual,
                    "Bono_Esc1": bono_esc1,
                    "Bono_Esc2": bono_esc2,
                    "Bono_Esc3": bono_esc3,
                    "Dif_Esc1": bono_esc1 - bono_actual,
                    "Dif_Esc2": bono_esc2 - bono_actual,
                    "Dif_Esc3": bono_esc3 - bono_actual,
                })

print(f"Processed {len(agents)} agents successfully.")
sum_act = sum(a["Bono_Actual"] for a in agents)
sum_e1 = sum(a["Bono_Esc1"] for a in agents)
sum_e2 = sum(a["Bono_Esc2"] for a in agents)
sum_e3 = sum(a["Bono_Esc3"] for a in agents)

print(f"Bono Actual Total : ${sum_act:12,.2f}")
print(f"Escenario 1 Total : ${sum_e1:12,.2f} (+{(sum_e1-sum_act)/sum_act*100:.1f}%)")
print(f"Escenario 2 Total : ${sum_e2:12,.2f} (+{(sum_e2-sum_act)/sum_act*100:.1f}%)")
print(f"Escenario 3 Total : ${sum_e3:12,.2f} (+{(sum_e3-sum_act)/sum_act*100:.1f}%)")
