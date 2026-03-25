import pandas as pd
import re
import sys

def normalize_code(raw_code):
    if re.match(r'^[a-zA-Z][-.\s]?\d{1,2}$', raw_code):
        lettre = re.search(r'[a-zA-Z]', raw_code).group(0).upper()
        chiffre = re.search(r'\d+', raw_code).group(0).zfill(2)
        return f'{lettre}-{chiffre}'
    return raw_code

try:
    print("Lecture de Bordereau_Sohaus_Clean.xlsx...")
    df_cleaned = pd.read_excel('Bordereau_Sohaus_Clean.xlsx')
    cleaned_codes = set(df_cleaned['Code'].dropna().astype(str))
    print(f"-> {len(cleaned_codes)} codes trouvés dans le fichier nettoyé.")

    print("\nOuverture de sohaus.xlsx...")
    xls = pd.ExcelFile('sohaus.xlsx')
    original_codes = set()
    RE_CODE = r'^([a-zA-Z][-.\s]?\d{1,2}|\d+(?:\.\d+)*)$'

    for sheet in xls.sheet_names:
        print(f"Analyse de la feuille : {sheet}...")
        df_orig = pd.read_excel(xls, sheet_name=sheet)
        for _, row in df_orig.iterrows():
            for cell in row:
                text = str(cell).strip()
                match = re.match(RE_CODE, text)
                if match and len(text) <= 15:
                    norm_code = normalize_code(match.group(1))
                    original_codes.add(norm_code)
                    break
        print(f"  -> Total codes trouvés jusqu'ici : {len(original_codes)}")

    missing_codes = sorted(list(original_codes - cleaned_codes))
    print(f'\n--- RAPPORT FINAL ---')
    print(f'Total codes dans l\'original : {len(original_codes)}')
    print(f'Total codes dans le nettoyé : {len(cleaned_codes)}')
    print(f'Nombre de codes MANQUANTS : {len(missing_codes)}')

    if missing_codes:
        print('\nListe des codes manquants :')
        for i in range(0, len(missing_codes), 10):
            print(", ".join(missing_codes[i:i+10]))

except Exception as e:
    print(f"\nERREUR : {e}")
