import pandas as pd
import re
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

# ─────────────────────────────────────────────
# CONFIGURATION
# ─────────────────────────────────────────────

NOM_FICHIER = "alysse.xls"
FICHIER_SORTIE = "alysse_Bordereau_Clean.xlsx"

# Regex codes articles : A-01, A.1, B 02, 3.1.2, etc.
RE_CODE_ARTICLE = r'^([a-zA-Z][-.\s]?\d{1,2}|\d+(?:\.\d+)*)$'

# ─────────────────────────────────────────────
# NETTOYAGE
# ─────────────────────────────────────────────

# Mots parasites à supprimer dans les désignations
MOTS_PARASITES = [
    "fourniture et pose", "fourniture & pose", "f&p", "f & p",
    "installation de", "installation d'", "mise en place de",
    "mise en oeuvre", "mise en œuvre", "y compris",
    "comprenant", "comprend", "suivant", "selon",
    "conform", "conforme", "cf.", "voir",
]

# Unités à supprimer (mot entier)
UNITES = [
    r"l['']unité", r"l['']ensemble", r"le mètre(?: linéaire)?",
    r"le m[23]", r"\bml\b", r"\bm²\b", r"\bm³\b",
    r"\bens\b", r"\bforfait\b", r"\bu\b", r"\bht\b",
]

# Specs techniques à supprimer
# ⚠️  DN, PN, Ø sont CONSERVÉS : ils permettent de distinguer des produits similaires
#     et sont essentiels pour le matching dans le PDF (ex: PVC DN75 vs PVC DN63)
SPECS_TECHNIQUES = [
    r'\d+[\.,]?\d*\s*(?:kw|btu|m2|m3|m²|m³|pa|°[cf]|m³/h|m3/h|l/s|l/h|w|va|db)\b',
    r'\d+\s*[xX×]\s*\d+(?:\s*[xX×]\s*\d+)?',           # 500x400
    r'\b(?:réf|ref|type|modèle|mod)\.?\s*:?\s*[\w\-\.]+',
    r'\bip\s*\d{2}\b',
    r'\bclass[e]?\s*[a-f0-9]+\b',
    r'\bpuissance\s*:?\s*\d+',
    r'\bcouleur\s*:?\s*\w+',
    r'\brac\.\s*\w+',
    r'\bpt\s*=\s*\d*',
]

def clean_designation(text: str) -> str:
    if not text or pd.isna(text):
        return ""
    
    text = str(text).strip()
    
    # Supprimer mots parasites (insensible à la casse)
    for mot in MOTS_PARASITES:
        text = re.sub(mot, ' ', text, flags=re.IGNORECASE)
    
    # Supprimer unités
    for unite in UNITES:
        text = re.sub(unite, ' ', text, flags=re.IGNORECASE)
    
    # Supprimer specs techniques
    for spec in SPECS_TECHNIQUES:
        text = re.sub(spec, ' ', text, flags=re.IGNORECASE)
    
    # Supprimer les parenthèses vides ou avec seulement des chiffres/specs
    text = re.sub(r'\([^)]{0,20}\)', '', text)
    
    # Nettoyer ponctuation orpheline en début/fin
    text = re.sub(r'^[\s:,\-/–]+', '', text)
    text = re.sub(r'[\s:,\-/–]+$', '', text)
    
    # Normaliser espaces
    text = re.sub(r'\s+', ' ', text).strip()
    
    # Mettre en title case
    return text.title() if text else ""


def is_noise(text: str) -> bool:
    """Renvoie True si le texte n'est qu'une unité ou un chiffre isolé."""
    if not text:
        return True
    noise = [
        r'^\d+[\.,]?\d*\s*(kw|btu|ml|m2|m3|mm|l/s|pa|°[cf])\s*$',
        r'^pt\s*=\s*$',
        r'^\d+$',
        r'^[a-z]{1,3}$',  # unité seule genre "ml" "u" "ht"
    ]
    for p in noise:
        if re.fullmatch(p, text.strip(), flags=re.IGNORECASE):
            return True
    return False


def normalize_code(raw: str) -> str:
    """Normalise le code article : A 01 → A-01, A.1 → A-01, 3.1.2 reste 3.1.2"""
    raw = raw.strip()
    # Format lettre + chiffres
    m = re.match(r'^([a-zA-Z])[-.\s]?(\d{1,2})$', raw)
    if m:
        return f"{m.group(1).upper()}-{m.group(2).zfill(2)}"
    return raw  # format numérique inchangé


# ─────────────────────────────────────────────
# EXTRACTION
# ─────────────────────────────────────────────

def extract_from_row(row) -> tuple[str | None, str]:
    cells = [str(c).strip() for c in row if str(c).strip() not in ('', 'nan')]
    
    for i, cell in enumerate(cells):
        if len(cell) > 15:
            continue
        if re.fullmatch(RE_CODE_ARTICLE, cell):
            code = normalize_code(cell)
            
            # Cherche la désignation dans les colonnes suivantes
            for next_cell in cells[i + 1:]:
                clean = next_cell.strip()
                if len(clean) > 3 and not is_noise(clean):
                    return code, clean
            
            # Aucune désignation trouvée après le code
            return code, ""
    
    return None, ""


def extract_bordereau(file_path: str) -> list[tuple[str, str]]:
    print(f"📂 Lecture : {file_path}")
    xls = pd.ExcelFile(file_path)
    results: dict[str, str] = {}

    for sheet in xls.sheet_names:
        df = pd.read_excel(xls, sheet_name=sheet, header=None)
        for _, row in df.iterrows():
            code, desc = extract_from_row(row)
            if not code or not desc:
                continue
            if "total" in desc.lower():
                continue
            # Garde la désignation la plus longue pour chaque code
            if code not in results or len(desc) > len(results[code]):
                results[code] = desc

    sorted_codes = sorted(results.keys())
    
    # ── Diagnostic continuité ──────────────────
    print("\n🔍 Continuité des codes :")
    sections: dict[str, list[int]] = {}
    for c in sorted_codes:
        m = re.match(r'^([A-Z])-(\d+)$', c)
        if m:
            letter, num = m.group(1), int(m.group(2))
            sections.setdefault(letter, []).append(num)
    
    if sections:
        for letter, nums in sorted(sections.items()):
            full = set(range(min(nums), max(nums) + 1))
            missing = sorted(full - set(nums))
            if missing:
                print(f"  ⚠️  Section {letter} : manque {missing}")
            else:
                print(f"  ✅ Section {letter} : complète ({max(nums)} entrées)")
    else:
        print("  💡 Format numérique détecté — pas d'analyse séquentielle.")
    
    return [(c, results[c]) for c in sorted_codes]


# ─────────────────────────────────────────────
# EXPORT EXCEL PROPRE
# ─────────────────────────────────────────────

def save_clean_excel(data: list[tuple[str, str]], output_path: str):
    wb = Workbook()
    ws = wb.active
    ws.title = "Produits"
    
    # Styles
    header_font = Font(name="Arial", bold=True, color="FFFFFF", size=11)
    header_fill = PatternFill("solid", fgColor="2E4057")
    cell_font = Font(name="Arial", size=10)
    alt_fill = PatternFill("solid", fgColor="F2F4F7")
    border = Border(
        bottom=Side(style="thin", color="D0D5DD"),
    )
    
    # En-têtes
    headers = ["Code Article", "Désignation (nettoyée)", "Désignation (originale)"]
    for col, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 22

    # Données
    skipped = 0
    written = 0
    for i, (code, raw_desc) in enumerate(data, start=2):
        clean = clean_designation(raw_desc)
        
        if len(clean) < 3:
            skipped += 1
            continue
        
        fill = alt_fill if i % 2 == 0 else PatternFill()
        
        for col, val in enumerate([code, clean, raw_desc], 1):
            cell = ws.cell(row=i, column=col, value=val)
            cell.font = cell_font
            cell.fill = fill
            cell.border = border
            cell.alignment = Alignment(vertical="center", wrap_text=(col == 2))
        
        written += 1

    # Largeurs colonnes
    ws.column_dimensions["A"].width = 14
    ws.column_dimensions["B"].width = 55
    ws.column_dimensions["C"].width = 55
    
    # Figer la ligne d'en-tête
    ws.freeze_panes = "A2"
    
    wb.save(output_path)
    print(f"\n✅ {written} produits exportés ({skipped} ignorés car trop courts).")
    print(f"💾 Fichier sauvegardé : {output_path}")


# ─────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────

if __name__ == "__main__":
    try:
        raw_data = extract_bordereau(NOM_FICHIER)
        print(f"\n📦 {len(raw_data)} codes extraits — nettoyage en cours...")
        save_clean_excel(raw_data, FICHIER_SORTIE)
        
        # Aperçu console
        print("\n── Aperçu (10 premiers) ──")
        for code, desc in raw_data[:10]:
            print(f"  {code:10s} │ {clean_designation(desc)}")
    
    except FileNotFoundError:
        print(f"❌ Fichier '{NOM_FICHIER}' introuvable. Vérifiez le chemin.")
    except Exception as e:
        print(f"❌ Erreur : {e}")
        raise