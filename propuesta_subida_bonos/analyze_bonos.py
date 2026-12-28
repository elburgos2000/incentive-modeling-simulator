import csv
import glob
import os

files = [
    ("Factura", r"C:\Users\YOUR_USER\.gemini\antigravity\scratch\propuesta_subida_bonos\factura_data.csv"),
    ("MASS Nuevos", r"C:\Users\YOUR_USER\.gemini\antigravity\scratch\propuesta_subida_bonos\mass_nuevos.csv"),
    ("MASS Antiguos", r"C:\Users\YOUR_USER\.gemini\antigravity\scratch\propuesta_subida_bonos\mass_antiguos.csv"),
    ("Soho Antiguos", r"C:\Users\YOUR_USER\.gemini\antigravity\scratch\propuesta_subida_bonos\soho_antiguos.csv"),
    ("Soho Nuevos", r"C:\Users\YOUR_USER\.gemini\antigravity\scratch\propuesta_subida_bonos\soho_nuevos.csv"),
    ("Easy", r"C:\Users\YOUR_USER\.gemini\antigravity\scratch\propuesta_subida_bonos\easy.csv"),
    ("Ops_Member_1289", r"C:\Users\YOUR_USER\.gemini\antigravity\scratch\propuesta_subida_bonos\easy_bo.csv"),
]

total_all_bonos = 0
total_all_agents = 0

for name, path in files:
    with open(path, "r", encoding="utf-8") as f:
        # read lines
        reader = list(csv.reader(f))
        header = None
        rows = []
        for r in reader:
            if not r or not any(r): continue
            if "Agente" in r:
                header = r
            elif header:
                rows.append(r)
        
        # find Bono column
        bono_idx = None
        for i, col in enumerate(header):
            if col.strip() == "Bono":
                bono_idx = i
                break
        
        bonos = []
        for r in rows:
            val_str = r[bono_idx].replace(",", "").replace("$", "").strip() if bono_idx < len(r) else "0"
            try:
                b = float(val_str)
            except:
                b = 0.0
            bonos.append(b)
        
        count = len(bonos)
        count_comis = sum(1 for b in bonos if b > 0)
        sum_bono = sum(bonos)
        avg = sum_bono / count_comis if count_comis > 0 else 0
        total_all_bonos += sum_bono
        total_all_agents += count
        print(f"{name:15}: Agents={count:3}, Comisionantes={count_comis:3}, SumBono=${sum_bono:12,.2f}, Avg=${avg:10,.2f}")

print("-" * 65)
print(f"TOTAL CALCULATED: Agents={total_all_agents}, SumBono=${total_all_bonos:12,.2f}")
