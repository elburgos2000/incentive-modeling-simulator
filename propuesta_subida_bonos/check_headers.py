import csv
import glob

for f in ["factura_data.csv", "mass_nuevos.csv", "mass_antiguos.csv", "soho_antiguos.csv", "soho_nuevos.csv", "easy.csv", "easy_bo.csv"]:
    path = "C:/Users/YOUR_USER/.gemini/antigravity/scratch/propuesta_subida_bonos/" + f
    with open(path, "r", encoding="utf-8") as fp:
        r = list(csv.reader(fp))
        # find header
        for row in r:
            if "Agente" in row:
                print(f"=== {f} ===")
                print(f"Cols ({len(row)}): {row[:15]}... Bono at col {[i for i,c in enumerate(row) if 'Bono' in c]}")
                break
