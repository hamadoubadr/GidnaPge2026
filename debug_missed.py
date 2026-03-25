import pandas as pd

xls = pd.ExcelFile('sohaus.xlsx')
targets = ['3.1.7.1.1', '3.2.1.1.1.4', '3.2.1.1.1.5']

print(f"Recherche des codes : {targets}\n")

for sheet in xls.sheet_names:
    df = pd.read_excel(xls, sheet_name=sheet)
    for i, row in df.iterrows():
        cells = [str(c).strip() for c in row]
        for t in targets:
            if t in cells:
                print(f"--- Trouvé dans la feuille '{sheet}', ligne {i+2} ---")
                print("Ligne complète :", " | ".join(cells))
                print("-" * 50)
