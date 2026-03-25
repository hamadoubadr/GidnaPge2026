import json
import pdfplumber
import pandas as pd
from groq import Groq
from tqdm import tqdm
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

# ─── CONFIG ─────────────────────────────────────────────────────────────────
client = Groq(api_key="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")
MODEL = "llama-3.1-8b-instant"

PDF_FILE      = "descriptif.pdf"
EXCEL_CLEANED = "alysse_Bordereau_Clean.xlsx"
OUTPUT_EXCEL  = "alysse_Rapport_Marques_Specs.xlsx"
OUTPUT_JSON   = "alysse_rapport_final.json"

# ─── PHASE 0 : CHARGEMENT EXCEL ─────────────────────────────────────────────
print("📂 Phase 0 : Lecture de l'Excel de référence...")
df_ref = pd.read_excel(EXCEL_CLEANED)

# ✅ Colonnes exactes du fichier Bordereau_Clean.xlsx
COL_CODE = "Code Article"
COL_NET  = "Désignation (nettoyée)"
COL_ORIG = "Désignation (originale)"

for col in [COL_CODE, COL_NET, COL_ORIG]:
    if col not in df_ref.columns:
        raise ValueError(
            f"❌ Colonne manquante : '{col}'\n"
            f"   Colonnes trouvées : {list(df_ref.columns)}"
        )

# Dictionnaire { code: { nom_net, nom_orig } }
dictionnaire_produits = {}
for _, row in df_ref.iterrows():
    code     = str(row[COL_CODE]).strip()
    nom_net  = str(row[COL_NET]).strip()
    nom_orig = str(row[COL_ORIG]).strip()
    if code and code != "nan":
        dictionnaire_produits[code] = {"nom_net": nom_net, "nom_orig": nom_orig}

# ⚠️  STRATÉGIE DE MATCHING :
# On utilise la désignation ORIGINALE comme référence principale car elle contient
# DN, PN, Ø et les specs qui permettent de distinguer "PVC DN75" de "PVC DN63".
# La désignation nettoyée (plus courte) est donnée en complément uniquement.
liste_prompt = "\n".join(
    f"- {code} : {d['nom_orig']}"
    for code, d in dictionnaire_produits.items()
)
print(f"   ✅ {len(dictionnaire_produits)} produits chargés.")

# ─── PROMPT SYSTÈME ─────────────────────────────────────────────────────────
system_prompt = f"""Tu es un expert ingénieur BTP. 
On te donne une LISTE DE PRODUITS (avec leur Code) à retrouver dans un extrait de CCTP.

LISTE DES PRODUITS À CHERCHER :
{liste_prompt}

RÈGLES STRICTES :
1. Cherche les produits de cette liste dans le texte. Accepte les variantes orthographiques
   (ex: "PPR Ø20" ≈ "PPR diamètre 20", "PVC DN75" ≈ "tube PVC 75mm").
2. Si un produit est trouvé (même partiellement), extrais : marque, modèle, specs, normes.
3. Si aucune marque n'est citée dans le texte, mets "Non précisée".
4. Si aucun produit de la liste n'est présent dans cet extrait, retourne {{"extractions": []}}.
5. Ne jamais inventer d'informations absentes du texte.
6. Réponds UNIQUEMENT en JSON valide, sans texte avant ou après.

FORMAT JSON STRICT :
{{
  "extractions": [
    {{
      "code": "Code EXACT de la liste",
      "produit_trouve": "Nom exact tel qu'écrit dans le PDF",
      "marque": "Marque citée ou Non précisée",
      "modele": "Modèle/référence ou Non précisé",
      "details": "DN, PN, Ø, pression, débit, dimensions...",
      "point_vigilance": "Normes, certifications, contraintes"
    }}
  ]
}}
"""

# ─── EXTRACTION PDF ─────────────────────────────────────────────────────────
def extract_text_pdf(pdf_path: str) -> str:
    pages = []
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            pages.append(page.extract_text(layout=True) or "")
    return "\n\n".join(pages)

def chunk_text(text: str, chunk_size=6000, overlap=1000) -> list:
    chunks, start = [], 0
    while start < len(text):
        chunks.append(text[start:start + chunk_size])
        start += chunk_size - overlap
    return chunks

# ─── EXTRACTION IA ──────────────────────────────────────────────────────────
def run_extraction() -> dict:
    print("\n📄 Phase 1 : Extraction du texte PDF...")
    full_text = extract_text_pdf(PDF_FILE)
    chunks = chunk_text(full_text)
    print(f"   → {len(chunks)} segments à analyser.")

    final_results = {}  # { code: item }

    print("\n🤖 Phase 2 : Analyse IA...")
    for chunk in tqdm(chunks):
        try:
            response = client.chat.completions.create(
                messages=[
                    {"role": "system", "content": system_prompt},
                    {"role": "user",   "content": f"Extrait du CCTP :\n\n{chunk}"}
                ],
                model=MODEL,
                response_format={"type": "json_object"},
                temperature=0.0,
            )
            items = json.loads(response.choices[0].message.content).get("extractions", [])

            for item in items:
                code = str(item.get("code", "")).strip()
                if code not in dictionnaire_produits:
                    continue
                # Garde le résultat avec le plus de détails pour chaque code
                if code not in final_results or len(item.get("details") or "") > len(final_results[code].get("details") or ""):
                    final_results[code] = item

        except Exception as e:
            print(f"⚠️ Erreur lors de l'analyse d'un segment : {e}")
            continue

    return final_results

# ─── EXPORT EXCEL ───────────────────────────────────────────────────────────
def export_excel(final_results: dict) -> int:
    wb = Workbook()
    ws = wb.active
    ws.title = "Rapport Marques & Specs"

    # Styles
    hdr_font  = Font(name="Arial", bold=True, color="FFFFFF", size=10)
    hdr_fill  = PatternFill("solid", fgColor="2E4057")
    ok_fill   = PatternFill("solid", fgColor="D6F0D6")
    ko_fill   = PatternFill("solid", fgColor="FDECEA")
    alt_fill  = PatternFill("solid", fgColor="F2F4F7")
    cell_font = Font(name="Arial", size=9)
    border    = Border(bottom=Side(style="thin", color="D0D5DD"))
    center    = Alignment(horizontal="center", vertical="center")
    wrap      = Alignment(vertical="center", wrap_text=True)

    headers = [
        "Code Article", "Désignation", "Statut",
        "Produit trouvé (PDF)", "Marque", "Modèle",
        "Specs techniques", "Points de vigilance"
    ]
    for col, h in enumerate(headers, 1):
        c = ws.cell(row=1, column=col, value=h)
        c.font = hdr_font
        c.fill = hdr_fill
        c.alignment = center
    ws.row_dimensions[1].height = 20
    ws.freeze_panes = "A2"

    trouve_count = 0
    for i, (code, meta) in enumerate(dictionnaire_produits.items(), start=2):
        result = final_results.get(code)
        statut = "✅ Trouvé" if result else "❌ Non trouvé"
        row_fill = ok_fill if result else ko_fill

        values = [
            code,
            meta["nom_net"],
            statut,
            result.get("produit_trouve", "—") if result else "—",
            result.get("marque",         "—") if result else "—",
            result.get("modele",         "—") if result else "—",
            result.get("details",        "—") if result else "—",
            result.get("point_vigilance","—") if result else "—",
        ]

        for col, val in enumerate(values, 1):
            c = ws.cell(row=i, column=col, value=val)
            c.font = cell_font
            c.border = border
            # Colonnes 1-3 : couleur statut | reste : alternance
            c.fill = row_fill if col <= 3 else (alt_fill if i % 2 == 0 else PatternFill())
            c.alignment = center if col <= 3 else wrap

        if result:
            trouve_count += 1

    # Largeurs
    for col, w in enumerate([14, 45, 12, 35, 20, 20, 50, 45], 1):
        ws.column_dimensions[ws.cell(1, col).column_letter].width = w

    wb.save(OUTPUT_EXCEL)
    return trouve_count

# ─── MAIN ────────────────────────────────────────────────────────────────────
if __name__ == "__main__":
    final_results = run_extraction()

    with open(OUTPUT_JSON, "w", encoding="utf-8") as f:
        json.dump(list(final_results.values()), f, indent=2, ensure_ascii=False)

    print("\n📊 Phase 3 : Génération du rapport Excel...")
    trouve = export_excel(final_results)
    total  = len(dictionnaire_produits)

    print(f"\n{'='*50}")
    print(f"  ✅ Trouvés   : {trouve}/{total}")
    print(f"  ❌ Non trouvés : {total - trouve}/{total}")
    print(f"  💾 Rapport   : {OUTPUT_EXCEL}")
    print(f"  💾 JSON brut : {OUTPUT_JSON}")
    print(f"{'='*50}")