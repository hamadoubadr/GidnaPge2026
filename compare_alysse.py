import pandas as pd
import re
import json

NOM_FICHIER_XLS = "alysse.xls"
NOM_FICHIER_JSON = "alysse_rapport_final.json"

RE_CODE_ARTICLE = r'^([a-zA-Z][-.\s]?\d{1,2}|\d+(?:\.\d+)*)$'

def normalize_code(raw: str) -> str:
    raw = str(raw).strip()
    m = re.match(r'^([a-zA-Z])[-.\s]?(\d{1,2})$', raw)
    if m:
        return f"{m.group(1).upper()}-{m.group(2).zfill(2)}"
    return raw

def is_noise(text: str) -> bool:
    if not text:
        return True
    noise = [
        r'^\d+[\.,]?\d*\s*(kw|btu|ml|m2|m3|mm|l/s|pa|°[cf])\s*$',
        r'^pt\s*=\s*$',
        r'^\d+$',
        r'^[a-z]{1,3}$',
    ]
    for p in noise:
        if re.fullmatch(p, text.strip(), flags=re.IGNORECASE):
            return True
    return False

def extract_from_row(row) -> tuple[str | None, str]:
    cells = [str(c).strip() for c in row if str(c).strip() not in ('', 'nan')]
    for i, cell in enumerate(cells):
        if len(cell) > 15:
            continue
        if re.fullmatch(RE_CODE_ARTICLE, cell):
            code = normalize_code(cell)
            for next_cell in cells[i + 1:]:
                clean = next_cell.strip()
                if len(clean) > 3 and not is_noise(clean):
                    return code, clean
            return code, ""
    return None, ""

def get_xlsx_data(file_path):
    xls = pd.ExcelFile(file_path)
    results = {}
    for sheet in xls.sheet_names:
        df = pd.read_excel(xls, sheet_name=sheet, header=None)
        for _, row in df.iterrows():
            code, desc = extract_from_row(row)
            if code and desc:
                if "total" in desc.lower():
                    continue
                if code not in results or len(desc) > len(results[code]):
                    results[code] = desc
    return results

def compare():
    print(f"--- Comparaison de {NOM_FICHIER_XLS} et {NOM_FICHIER_JSON} ---")
    
    excel_data = get_xlsx_data(NOM_FICHIER_XLS)
    excel_codes = set(excel_data.keys())
    
    with open(NOM_FICHIER_JSON, 'r', encoding='utf-8') as f:
        json_data = json.load(f)
    
    json_codes = set(item['code'] for item in json_data)
    
    missing_in_json = excel_codes - json_codes
    extra_in_json = json_codes - excel_codes
    
    print(f"Nombre de codes dans l'Excel: {len(excel_codes)}")
    print(f"Nombre de codes dans le JSON: {len(json_codes)}")
    
    if not missing_in_json:
        print("✅ Tous les codes de l'Excel sont présents dans le JSON.")
    else:
        print(f"❌ {len(missing_in_json)} codes de l'Excel sont MANQUANTS dans le JSON:")
        for code in sorted(missing_in_json):
            print(f"  - {code}: {excel_data[code]}")
            
    if extra_in_json:
        print(f"ℹ️ {len(extra_in_json)} codes sont dans le JSON mais pas dans l'extraction standard de l'Excel:")
        # print(sorted(extra_in_json))

if __name__ == "__main__":
    compare()
