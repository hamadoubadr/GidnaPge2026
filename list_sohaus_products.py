import pandas as pd
import re

MOTS_PARASITES = [
    "fourniture et pose", "fourniture & pose", "f&p", "f & p",
    "installation de", "installation d'", "mise en place de",
    "mise en oeuvre", "mise en œuvre", "y compris",
    "comprenant", "comprend", "suivant", "selon",
    "conform", "conforme", "cf.", "voir",
]
UNITES = [
    r"l['']unité", r"l['']ensemble", r"le mètre(?: linéaire)?",
    r"le m[23]", r"\bml\b", r"\bm²\b", r"\bm³\b",
    r"\bens\b", r"\bforfait\b", r"\bu\b", r"\bht\b",
]
SPECS_TECHNIQUES = [
    r'\d+[\.,]?\d*\s*(?:kw|btu|m2|m3|m²|m³|pa|°[cf]|m³/h|m3/h|l/s|l/h|w|va|db)\b',
    r'\d+\s*[xX×]\s*\d+(?:\s*[xX×]\s*\d+)?',           
    r'\b(?:réf|ref|type|modèle|mod)\.?\s*:?\s*[\w\-\.]+',
    r'\bip\s*\d{2}\b',
    r'\bclass[e]?\s*[a-f0-9]+\b',
    r'\bpuissance\s*:?\s*\d+',
    r'\bcouleur\s*:?\s*\w+',
    r'\brac\.\s*\w+',
    r'\bpt\s*=\s*\d*',
]
RE_CODE_ARTICLE = r'^([a-zA-Z][-.\s]?\d{1,2}|\d+(?:\.\d+)*)$'

def clean_designation(text: str) -> str:
    if not text or pd.isna(text):
        return ""
    text = str(text).strip()
    for mot in MOTS_PARASITES:
        text = re.sub(mot, ' ', text, flags=re.IGNORECASE)
    for unite in UNITES:
        text = re.sub(unite, ' ', text, flags=re.IGNORECASE)
    for spec in SPECS_TECHNIQUES:
        text = re.sub(spec, ' ', text, flags=re.IGNORECASE)
    text = re.sub(r'\(.*?\)', '', text)
    text = re.sub(r'^[\s:,\-/–]+', '', text)
    text = re.sub(r'[\s:,\-/–]+$', '', text)
    text = re.sub(r'\s+', ' ', text).strip()
    return text.title() if text else ""

def is_noise(text: str) -> bool:
    if not text: return True
    noise = [
        r'^\d+[\.,]?\d*\s*(kw|btu|ml|m2|m3|mm|l/s|pa|°[cf])\s*$',
        r'^pt\s*=\s*$',
        r'^\d+$',
        r'^[a-z]{1,3}$',
    ]
    for p in noise:
        if re.fullmatch(p, text.strip(), flags=re.IGNORECASE): return True
    return False

def normalize_code(raw: str) -> str:
    raw = str(raw).strip()
    m = re.match(r'^([a-zA-Z])[-.\s]?(\d{1,2})$', raw)
    if m:
        return f"{m.group(1).upper()}-{m.group(2).zfill(2)}"
    return raw

def extract_from_row(row) -> tuple[str | None, str]:
    cells = [str(c).strip() for c in row if str(c).strip() not in ('', 'nan')]
    for i, cell in enumerate(cells):
        if len(cell) > 15: continue
        if re.fullmatch(RE_CODE_ARTICLE, cell):
            code = normalize_code(cell)
            for next_cell in cells[i + 1:]:
                clean = next_cell.strip()
                if len(clean) > 3 and not is_noise(clean):
                    return code, clean
            return code, ""
    return None, ""

def list_all_products(filename):
    xls = pd.ExcelFile(filename, engine='openpyxl')
    all_items = []
    
    for sheet in xls.sheet_names:
        df = pd.read_excel(xls, sheet_name=sheet, header=None)
        for _, row in df.iterrows():
            code, desc = extract_from_row(row)
            if code and desc:
                if "total" in desc.lower(): continue
                all_items.append((code, clean_designation(desc)))
    
    # Print the findings
    print(f"--- LISTE DES PRODUITS EXTRAITS DE {filename} ---")
    print(f"Nombre total d'articles trouvés : {len(all_items)}")
    print("-" * 50)
    for code, clean in all_items:
        print(f"[{code}] {clean}")

if __name__ == "__main__":
    list_all_products('sohaus.xlsx')
