import streamlit as st
import pandas as pd
import re
import json
import time
import io
import os
import pdfplumber
import docx2txt
from groq import Groq
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from tqdm import tqdm
from pypdf import PdfReader
from fpdf import FPDF
from PIL import Image
import base64
from fpdf import FPDF

# ─────────────────────────────────────────────────────────────────────────────
# PDF EXPORT FUNCTIONS
# ─────────────────────────────────────────────────────────────────────────────

class ProjectPDF(FPDF):
    def header(self):
        # Path to logo
        logo_path = r"C:\Users\Admin\Documents\stage pfe\agent1 asus\logo gidnai.png"
        
        # Draw a top bar with Navy Blue
        self.set_fill_color(43, 56, 93)
        self.rect(0, 0, 210, 30, 'F')
        
        try:
            # Place Logo in header (adjust size as needed)
            self.image(logo_path, x=10, y=5, h=20)
        except:
            pass
            
        self.set_font('Helvetica', 'B', 16)
        self.set_text_color(255, 255, 255)
        self.set_y(10)
        self.cell(0, 10, 'RAPPORT DE SYNTHÈSE EXPERT', 0, 1, 'R')
        self.ln(10)

    def footer(self):
        self.set_y(-15)
        self.set_font('Helvetica', 'I', 8)
        self.set_text_color(100, 100, 100)
        self.cell(0, 10, f'Document généré par GIDNAI AI Systems - Page {self.page_no()}', 0, 0, 'C')

def generate_pdf_report(admin_data, tech_data=None, cover_img=None):
    pdf = ProjectPDF()
    pdf.set_auto_page_break(auto=True, margin=20)
    
    # Optional: Include cover page as first page for visual verification
    if cover_img:
        pdf.add_page()
        pdf.ln(10)
        pdf.set_font('Helvetica', 'B', 14)
        pdf.set_text_color(46, 64, 87)
        pdf.cell(0, 10, "RÉFÉRENCE VISUELLE (PAGE DE GARDE ORIGINALE)", 0, 1, 'C')
        pdf.ln(5)
        
        # Save PIL image to temp file for FPDF
        cover_path = "temp_cover_report.png"
        cover_img.save(cover_path)
        
        # Calculate aspect ratio to fit page
        img_w, img_h = cover_img.size
        # A4 is 210mm wide. Use 180mm width.
        pdf.image(cover_path, x=15, y=40, w=180)
        
    pdf.add_page()
    
    def clean_md(text):
        # Remove bold markers and header symbols
        text = text.replace('**', '').replace('###', '').replace('##', '').replace('#', '')
        # Handle special French characters and common symbols that crash FPDF Latin-1
        replacements = {
            '•': '-', '✅': '[OK]', '❌': '[X]',
            '‘': "'", '’': "'", '“': '"', '”': '"',
            'Œ': 'OE', 'œ': 'oe', '…': '...', '–': '-', '—': '-',
            '≤': '<=', '≥': '>=', '√': 'V/', '≈': '~', '×': 'x',
            '→': '->', '■': '-', '□': '-', '▪': '-',
            '±': '+/-', '÷': '/', '≠': '!=',
        }
        for old, new in replacements.items():
            text = text.replace(old, new)
        text = text.encode('latin-1', 'replace').decode('latin-1')
        return text.strip()

    # Title
    pdf.ln(10)
    pdf.set_font('Helvetica', 'B', 14)
    pdf.set_text_color(46, 64, 87)
    pdf.cell(0, 10, "1. SYNTHÈSE ADMINISTRATIVE & GÉNÉRALE", 0, 1, 'L')
    pdf.ln(2)
    
    # Content Logic
    lines = admin_data.split('\n')
    for line in lines:
        line = clean_md(line)
        if not line: 
            pdf.ln(2)
            continue
            
        if re.match(r'^\d+\.', line):
            pdf.ln(4)
            # Section background in light orange or grey
            pdf.set_fill_color(245, 245, 245)
            pdf.set_font('Helvetica', 'B', 11)
            pdf.set_text_color(227, 93, 43) # Orange for section titles
            pdf.cell(0, 8, f"  {line}", 0, 1, 'L', fill=True)
            pdf.ln(2)
        elif line.startswith('-') or line.startswith('*'):
            pdf.set_font('Helvetica', '', 10)
            pdf.set_text_color(0, 0, 0)
            pdf.set_x(15)
            pdf.multi_cell(0, 6, line)
        else:
            pdf.set_font('Helvetica', '', 10)
            pdf.set_text_color(30, 30, 30)
            pdf.multi_cell(0, 6, line)

    # Synthèse Technique (if exists)
    if tech_data:
        pdf.add_page()
        pdf.set_font('Helvetica', 'B', 14)
        pdf.set_text_color(46, 64, 87)
        pdf.cell(0, 10, "2. SYNTHÈSE TECHNIQUE (EXTRACTION BORDEREAU)", 0, 1, 'L')
        pdf.ln(5)
        
        pdf.set_font('Helvetica', '', 10)
        pdf.set_text_color(0, 0, 0)
        tech_clean = clean_md(tech_data)
        pdf.multi_cell(0, 6, tech_clean.encode('latin-1', 'replace').decode('latin-1'))
        
    return bytes(pdf.output())

def run_admin_synthesis(full_text, groq_client, cover_img=None):
    text_prompt = """Tu es l'ingénieur conseil expert de GIDNA. 
Effectue une synthèse ADMINISTRATIVE, ORGANISATIONNELLE et STRATÉGIQUE complète du projet à partir du descriptif (DCE).

Ta réponse doit obligatoirement être structurée selon ces 9 points clés :

### 1. CARTE D'IDENTITÉ DU PROJET & ÉCOSYSTÈME
*   **Identité** : MOA (NAVIS PROPERTY), Architecte (KS.STUDIO), BET (OMNIUM TECHNOLOGIQUE).
*   **Données Chronologiques** : RÉCUPÈRE UNIQUEMENT LES DATES PRÉSENTES (ex: date d'émission). **INTERDICTION FORMELLE d'inventer des dates de chantier (ex: 01/03/2025) si elles ne sont pas écrites.**

### 2. ANALYSE TECHNIQUE PAR LOT (FOCUS FLUIDES/CVC/PISCINE)
*   **Spécifications Critiques** : Relève les paramètres techniques précis (ex: PRESSIONS RIA 2.5 bars, débits, vitesses d'eau, températures).
*   **Méthodes de Calcul** : Repère les formules mentionnées (ex: formule de Flamant, calculs de déperditions).
*   **Équipements Spéciaux** : Détails sur la Piscine (filtres, UV, pompes), Climatisation, et Surpression.

### 3. MARQUES DE RÉFÉRENCE ET QUALITÉ
*   **Marques Prescrites** : Identifie les marques prioritaires ou de référence (ex: DAIKIN pour le VRF, GRUNDFOS). **Distinction cruciale** : Entre les marques mentionnées au bordereau et celles imposées par le descriptif technique (CCTP/CPT). Priorise le descriptif technique.
*   **Qualité des Matériaux** : Spécifications exactes des matériaux (Cuivre, PVC, Fonte, etc.) et normes réelles du document (AFNOR, DTU, NF). **N'invoque PAS de labels comme HQE ou LEED s'ils ne sont pas explicitement requis.**

### 4. MATRICE DES INTERFACES ET LIMITES DE PRESTATIONS
*   **Démarcation Lot par Lot** : Qui gère les réservations, l'alimentation électrique des équipements, et l'étanchéité des passages.

### 5. FORMALISME DE SOUMISSION, VISAS & ÉCHANTILLONNAGE
*   **Exigences de Validation** : Note de calcul, plans d'exécution, et fiches techniques à faire valider par le BET/BC.
*   **Échantillonnage** : Procédure d'agrément avant toute commande.

### 6. EXIGENCES DE PERFORMANCE, ESSAIS & CONTRÔLES
*   **Essais de Réception** : Protocoles de mise en pression, tests acoustiques (mesurer dB par local), et équilibrage aéraulique.

### 7. PHASAGE ET CONTRAINTES DE RÉALISATION
*   **Contraintes de Site** : Accès, nuisances, et coordination inter-entreprises.

### 8. LIVRABLES DOE ET MAINTENANCE
*   **Délai de Garantie** : **RELEVER LE DÉLAI EXACT (ex: 1 an). Ne JAMAIS mettre 2 ans par défaut.**
*   **Composition du DOE** : Liste des pièces finales attendues.

### 9. CADRE FINANCIER ET RÉCEPTION
*   **Modalités de Paiement** : Prix unitaires/forfaitaires, caution provisoire, et retenue de garantie.
*   **Vigilance Expertise** : Relève toute clause inhabituelle ou risque technique majeur.

CONSIGNE DE VÉRITÉ TERRAIN CRITIQUE : 
1. SI UNE INFO N'EST PAS DANS LE TEXTE, ÉCRIS "NON SPÉCIFIÉ". 
2. NE JAMAIS EXTRAPOLER de dates, de labels écologiques ou de durées de garantie standards. 
3. L'EXHAUSTIVITÉ TECHNIQUE est ta priorité : marques, calculs, pressions.
"""
    doc_len = len(full_text)
    # Échantillonnage intelligent par points stratégiques (Calibré pour TPM < 30k)
    context_parts = [
        full_text[:15000], # Début (Admin)
        full_text[doc_len//4 - 4000 : doc_len//4 + 4000] if doc_len > 40000 else "", # 25%
        full_text[doc_len//2 - 4000 : doc_len//2 + 4000] if doc_len > 25000 else "", # 50%
        full_text[3*doc_len//4 - 4000 : 3*doc_len//4 + 4000] if doc_len > 60000 else "", # 75%
        full_text[-10000:] # Fin
    ]
    
    # Recherche spécifique multi-occurrences ciblée
    mots_cles_techniques = ["piscine", "ria", "surpresseur", "climatisation", "daikin", "grundfos", "flamant", "pression", "vitesse", "température", "bars", "débit", "l/s", "m3/h", "m/s", "32°c", "5°c", "été", "hiver", "vmc", "lavabo", "douche"]
    extra_context = ""
    for kw in mots_cles_techniques:
        # Top 2 extraits par thématique pour limiter les tokens
        matches = list(re.finditer(r'.{0,1000}' + re.escape(kw) + r'.{0,1000}', full_text, flags=re.IGNORECASE | re.DOTALL))
        for i, match in enumerate(matches[:2]): 
            snippet = match.group(0)
            if snippet not in extra_context:
                extra_context += f"\n\n--- FOCUS TECHNIQUE : {kw.upper()} ---\n{snippet}"
    
    full_context = "\n\n[... EXTRAITS STRATÉGIQUES ET IDENTITÉ ...]\n\n".join([p for p in context_parts if p])
    full_context += extra_context
    
    try:
        if cover_img:
            buffered = io.BytesIO()
            cover_img.save(buffered, format="PNG")
            img_base64 = base64.b64encode(buffered.getvalue()).decode('utf-8')
            
            response = groq_client.chat.completions.create(
                messages=[
                    {
                        "role": "user",
                        "content": [
                            {"type": "text", "text": f"{text_prompt}\n\nDOCUMENT TECHNIQUE :\n{full_context}"},
                            {
                                "type": "image_url",
                                "image_url": {"url": f"data:image/png;base64,{img_base64}"}
                            }
                        ]
                    }
                ],
                model=VISION_MODEL,
                temperature=0.0,
            )
        else:
            response = groq_client.chat.completions.create(
                messages=[{"role": "user", "content": f"{text_prompt}\n\nCONTENU DU DOCUMENT :\n{full_context}"}],
                model=GROQ_MODEL,
                temperature=0.0,
            )
        return response.choices[0].message.content
    except Exception as e:
        return f"Erreur lors de la synthèse administrative complète : {e}"

def run_rc_synthesis(full_text, groq_client):
    text_prompt = """Tu es l'ingénieur conseil expert de GIDNA. 
Effectue une synthèse EXHAUSTIVE et STRATÉGIQUE du RÈGLEMENT DE CONSULTATION (RC).

Ta synthèse doit être UNIVERSELLE et structurée selon ces 6 sections clés :

### 1. PRÉSENTATION DE LA CONSULTATION
*   **Objet du Marché** : Intitulé exact et nature des travaux.
*   **Intervenants** : Maître d'Ouvrage et Maître d'œuvre délégué si cité.
*   **Consistance du Projet** : Détail du programme immobilier (niveaux, zones, usage).

### 2. CONDITIONS D'ÉLIGIBILITÉ ET CAPACITÉS EXIGÉES
*   **Critères Juridiques** : Forme des groupements autorisés (conjoint/solidaire).
*   **Capacités Techniques** : Chiffre d'affaires minimum, références similaires exigées (nombre et taille).
*   **Moyens Humains & Matériels** : Liste des profils clés (Conducteur de travaux, chefs d'équipe) et équipements minimums requis.

### 3. CONSTITUTION DU DOSSIER DE RÉPONSE (OFFRE)
*   **Dossier Administratif** : Statuts, PV, attestations CNSS/Impôts, CPS paraphé, caution provisoire (montant exact).
*   **Dossier Technique** : Mémoire justificatif, méthodologie, fiches techniques, planning de réalisation, certificats de qualification.
*   **Dossier Financier** : Acte d'engagement, BPU (Bordereau des Prix Unitaires), DQE (Détail Quantitatif Estimatif).

### 4. MODALITÉS DE SOUMISSION ET VALIDITÉ DES OFFRES
*   **Dépôt & Délais** : Date et heure limites de réception, adresse exacte, et mode de remise.
*   **Validité** : Délai d'engagement de l'entrepreneur (nombre de jours après dépôt).
*   **Variantes** : Autorisation ou interdiction de présenter des variantes techniques.

### 5. ASPECTS FINANCIERS ET GARANTIES CONTRACTUELLES
*   **Garanties Financières** : Caution provisoire, caution définitive (%), retenue de garantie (%).
*   **Assurances** : Responsabilité Civile (RC), Tous Risques Chantier (TRC), Décennale.
*   **Modalités de Paiement** : Délais de mandatement, révision des prix (formule si présente), intérêts moratoires.
*   **Pénalités** : Montants ou taux journaliers en cas de retard de livraison.

### 6. ANALYSE ET ÉVALUATION DES OFFRES
*   **Critères d'Élimination** : Motifs de rejet immédiat du dossier (pièces manquantes, offre non conforme).
*   **Système de Notation** : Barème détaillé de la note technique (Pondération %) et de la note financière (%).
*   **Méthode de Choix** : Offre la "mieux-disante" ou la "moins-disante".

CONSIGNE : Sois très précis sur les montants de caution, les porcentages de retenue et les délais impératifs. Ne rien inventer.
"""
    # RC context (usually fits in one go)
    full_context = full_text[:35000]
    
    try:
        response = groq_client.chat.completions.create(
            messages=[{"role": "user", "content": f"{text_prompt}\n\nCONTENU DU RC :\n{full_context}"}],
            model=GROQ_MODEL,
            temperature=0.0,
        )
        return response.choices[0].message.content
    except Exception as e:
        return f"Erreur lors de la synthèse du RC : {e}"

def run_unified_synthesis(desc_text, rc_text, groq_client, cover_img=None, progress_bar=None, status_text=None):
    """Synthèse globale fusionnant Descriptif + RC sans doublons."""
    
    if status_text: status_text.markdown("🔄 **Étape 1/3** : Préparation et lecture des documents respectifs...")
    if progress_bar: progress_bar.progress(10)
    
    prompt = """Tu es l'ingénieur conseil expert de GIDNA.
Tu as reçu DEUX documents d'un même projet :
- Le DESCRIPTIF TECHNIQUE (CCTP/DCE)
- Le RÈGLEMENT DE CONSULTATION (RC)

Produis UNE SEULE synthèse UNIFIÉE et EXHAUSTIVE. NE LAISSE AUCUN "Non spécifié" sans chercher profondément.

Structure ta synthèse ainsi :

### 1. CARTE D'IDENTITÉ & AMPLEUR DU PROJET
*   **Intervenants COMPLETS** : MOA, Architecte, BET, MAÎTRE D'OUVRAGE DÉLÉGUÉ (MOD), OPC (Ordonnancement, Pilotage, Coordination).
*   **Consistance & Ampleur** : Nature du projet, surface totale/SHOB, composantes annexes éventuelles (ex: villas/zones sous-sol couplées aux immeubles).
*   **LOCALISATION** : Adresse, ville, zone du projet.
*   **DATE LIMITE DE REMISE DES OFFRES** : Cherche l'heure et la date de dépôt dans le RC. À mettre EN GRAS.

### 2. CONDITIONS D'ÉLIGIBILITÉ & CAPACITÉS (du RC)
*   **Capacités financières** : CA exigé (préciser les années demandées, ex: 3 ou 4 derniers bilans).
*   **Dossier Technique** : CV, organigramme, moyens matériels, plan de charge de l'entreprise, fiches techniques, plan d'installation de chantier. TOUT lister.

### 3. ANALYSE TECHNIQUE PAR LOT (du Descriptif)
*   Spécifications critiques : pressions, débits, vitesses, températures.
*   Méthodes de calcul mentionnées.
*   Équipements spéciaux (Piscine, CVC, Surpression, etc.).

### 4. MARQUES DE RÉFÉRENCE & QUALITÉ (du Descriptif)
*   Marques prescrites avec distinction bordereau vs CCTP.
*   "ou similaire" si présent. Orthographe exacte.
*   Matériaux et normes (AFNOR, DTU, NF). Pas de labels inventés.

### 5. CONSTITUTION DU DOSSIER DE RÉPONSE & REMISE (du RC)
*   Dossier administratif, technique (fiches techniques), financier à fournir.
*   **LIEU ET MODALITÉS DE DÉPÔT** : Adresse exacte physique ou portail électronique.

### 6. INTERFACES, LIMITES DE PRESTATIONS & PHASAGE (du Descriptif)
*   Démarcation DÉTAILLÉE lot par lot : Cherche la section "Limites de prestations" ou similaire. Détaille Gros-Œuvre (réservations, gaines), Électricité, Menuiserie, Étanchéité.

### 7. ASPECTS FINANCIERS & GARANTIES (FUSIONNÉ Descriptif+RC)
*   **Cautions & Assurances** : Caution provisoire/définitive (cherche les % exacts). Assurance TRC (cherche le % exact du marché). RC/Décennale.
*   **COMPTE PRORATA** : Pourcentage (%), et le détail des modalités de prélèvement sur les décomptes (ex: 1% puis 2%).
*   **Modalités de paiement** : délai de règlement (cherche "jours").
*   **Délai de garantie** : EXACT. Si restitution de la retenue se fait 1 an après réception, note "12 mois".

### 8. FORMALISME & ÉVALUATION (FUSIONNÉ)
*   **Critères d'évaluation** : Processus d'ouverture (cherche "bi-étape", "analyse technique en premier").
*   **Essais de réception avec VALEURS PRÉCISES** : Cherche pression en bars (10 bars, 12 bars) et durée (24h) pour plomberie/CVC.

### 9. LIVRABLES DOE & ÉTUDES (du Descriptif)
*   **Plans d'exécution** : Délai pour validation (cherche "semaines").
*   **Composition exhaustive du DOE** : Nb d'exemplaires/tirages, présence de contre-calques, notices, certificats.

### 10. ALERTE INCOHÉRENCES INTERVENANTS
*   **Confrontation RC vs CCTP** : Compare scrupuleusement le nom de l'architecte cité dans le RC et celui sur la page de garde du CCTP. Signale toute contradiction (ex: ABC Studio vs XYZ).

CONSIGNES :
1. Si une info n'est pas dans les textes, écris "NON SPÉCIFIÉ".
2. Ne JAMAIS extrapoler de dates, labels écologiques ou durées standards.
3. Si une info apparaît dans les DEUX documents, cite-la UNE SEULE FOIS.
4. PRÉCISE la source entre parenthèses : (Descriptif), (RC) ou (Descriptif+RC).
"""
    if progress_bar: progress_bar.progress(30)
    if status_text: status_text.markdown("🔄 **Étape 2/3** : Extraction sémantique des clauses critiques (garanties, limites, délais)...")

    # Build context from both documents - STRICTLY LIMITED FOR GROQ 30k TPM LIMIT
    desc_len = len(desc_text)
    desc_parts = [
        desc_text[:8000],  # Début: intervenants, ampleur, localisation
        desc_text[-6000:]  # Fin: garanties, DOE, annexes
    ]
    # Recherche universelle pour extraire le contexte critique
    mots_cles = ["piscine", "ria", "surpresseur", "climatisation", "daikin", "grundfos",
                 "pression", "vitesse", "température", "débit", "garantie", "caution", "définitif",
                 "pénalité", "assurance", "trc", "retenue", "limite de prestation", "limites",
                 "gros-oeuvre", "gros oeuvre", "réservation", "étanchéité", "trappes",
                 "essai", "épreuve", "bars", "db", "hydraulique", "aéraulique",
                 "prorata", "compte prorata", "prélèvement", "décompte",
                 "date limite", "remise des", "dépôt", "plis", "portail",
                 "localisation", "situation", "adresse", "consistance", "programme", "shob", "surface", "villas", "sous-sol",
                 "architecte", "bureau d'étude", "opc", "maître d'ouvrage", "mod", "délégué",
                 "paiement", "règlement", "jours", "installation de chantier", "plan de charge",
                 "pondération", "bi-étape", "financière", "meilleurs dossiers", "chiffre d'affaires", "exercices",
                 "organigramme", "références", "contre-calques", "tirages", "notices", "doe", "semaines"]
    extra = ""
    # Search in BOTH documents - surgical extraction
    for kw in mots_cles:
        for source_name, source_text in [("DESCRIPTIF", desc_text), ("RC", rc_text)]:
            # 400 caractères de chaque côté (vs 800) pour économiser des tokens
            matches = list(re.finditer(r'.{0,400}' + re.escape(kw) + r'.{0,400}', source_text, flags=re.IGNORECASE | re.DOTALL))
            if matches:
                # On ne prend que la TOUTE 1ère occurrence pour éviter l'explosion de tokens
                snippet = matches[0].group(0)
                if snippet.strip() not in extra:
                    extra += f"\n--- {source_name}/{kw.upper()} ---\n{snippet}"

    desc_context = "\n[...]\n".join([p for p in desc_parts if p]) + extra
    
    # Smart RC context extraction - MUST FIT IN LIMITS
    rc_len = len(rc_text)
    if rc_len > 25000:
        rc_parts = [
            rc_text[:12000],  # Capacités, dates, objet
            rc_text[-10000:]  # Financier, pénalités, dépôt
        ]
        rc_context = "\n[...]\n".join(rc_parts)
    else:
        rc_context = rc_text

    full_context = f"=== DESCRIPTIF TECHNIQUE ===\n{desc_context}\n\n=== RÈGLEMENT DE CONSULTATION ===\n{rc_context}"

    if progress_bar: progress_bar.progress(60)
    if status_text: status_text.markdown("🔄 **Étape 3/3** : Agent IA en cours d'analyse croisée et fusion (peut prendre ~30 secondes)...")

    try:
        if cover_img:
            buffered = io.BytesIO()
            cover_img.save(buffered, format="PNG")
            img_b64 = base64.b64encode(buffered.getvalue()).decode('utf-8')
            response = groq_client.chat.completions.create(
                messages=[{"role": "user", "content": [
                    {"type": "text", "text": f"{prompt}\n\nDOCUMENTS :\n{full_context}"},
                    {"type": "image_url", "image_url": {"url": f"data:image/png;base64,{img_b64}"}}
                ]}],
                model=VISION_MODEL, temperature=0.0,
            )
        else:
            response = groq_client.chat.completions.create(
                messages=[{"role": "user", "content": f"{prompt}\n\nDOCUMENTS :\n{full_context}"}],
                model=GROQ_MODEL, temperature=0.0,
            )
        return response.choices[0].message.content
    except Exception as e:
        return f"Erreur lors de la synthèse unifiée : {e}"

# ─────────────────────────────────────────────────────────────────────────────
# CONFIGURATION & CONSTANTS
# ─────────────────────────────────────────────────────────────────────────────

GROQ_API_KEY_DEFAULT = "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"
GROQ_MODEL = "llama-3.3-70b-versatile"
VISION_MODEL = "meta-llama/llama-4-scout-17b-16e-instruct"

# Cleaning constants from extract_excel.py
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

# ─────────────────────────────────────────────────────────────────────────────
# CORE LOGIC FUNCTIONS (From extract excel.py)
# ─────────────────────────────────────────────────────────────────────────────

def clean_designation(text: str) -> str:
    if not text or pd.isna(text):
        return ""
    text = str(text).strip()
    # Suppression sélective pour éviter de vider les descriptions courtes
    for mot in MOTS_PARASITES:
        text = re.sub(r'\b' + re.escape(mot) + r'\b', ' ', text, flags=re.IGNORECASE)
    for unite in UNITES:
        text = re.sub(unite, ' ', text, flags=re.IGNORECASE)
    
    # On ne supprime les specs techniques que si la chaîne reste assez longue
    temp_text = text
    for spec in SPECS_TECHNIQUES:
        temp_text = re.sub(spec, ' ', temp_text, flags=re.IGNORECASE)
    
    if len(temp_text.strip()) > 5:
        text = temp_text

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
    raw = raw.strip()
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

def process_excel_bordereau(file_content) -> pd.DataFrame:
    xls = pd.ExcelFile(file_content)
    results: dict[str, str] = {}
    for sheet in xls.sheet_names:
        df = pd.read_excel(xls, sheet_name=sheet, header=None)
        for _, row in df.iterrows():
            code, desc = extract_from_row(row)
            if not code or not desc: continue
            if "total" in desc.lower(): continue
            if code not in results or len(desc) > len(results[code]):
                results[code] = desc
    
    sorted_codes = sorted(results.keys())
    data = []
    for code in sorted_codes:
        raw_desc = results[code]
        clean_desc = clean_designation(raw_desc)
        if len(clean_desc) >= 3:
            data.append({"Code Article": code, "Désignation (nettoyée)": clean_desc, "Désignation (originale)": raw_desc})
    
    return pd.DataFrame(data)

# ─────────────────────────────────────────────────────────────────────────────
# CORE LOGIC FUNCTIONS (From app2.py)
# ─────────────────────────────────────────────────────────────────────────────

def extract_text_pdf(pdf_file) -> str:
    pages = []
    with pdfplumber.open(pdf_file) as pdf:
        for page in pdf.pages:
            pages.append(page.extract_text(layout=True) or "")
    return "\n\n".join(pages)

def chunk_text(text: str, chunk_size=6000, overlap=1000) -> list:
    chunks, start = [], 0
    while start < len(text):
        chunks.append(text[start:start + chunk_size])
        start += chunk_size - overlap
    return chunks

def run_ia_synthesis(df_ref, full_text, groq_client):
    # Dictionnaire { code: { nom_net, nom_orig } }
    dictionnaire_produits = {}
    for _, row in df_ref.iterrows():
        code = str(row["Code Article"]).strip()
        dictionnaire_produits[code] = {"nom_net": row["Désignation (nettoyée)"], "nom_orig": row["Désignation (originale)"]}

    liste_prompt = "\n".join(f"- {code} : {d['nom_orig']}" for code, d in dictionnaire_produits.items())

    system_prompt = f"""Tu es un expert ingénieur BTP spécialisé en analyse de documents techniques (CCTP). 
Ta mission est d'extraire les spécifications précises des produits listés ci-après.

LISTE DES PRODUITS À CHERCHER :
{liste_prompt}

DIRECTIVES D'EXTRACTION CRUCIALES :
1. MARQUES : Relève TOUTES les marques citées. Si le texte dit "Marque X ou similaire", écris impérativement "X ou similaire".
2. ORTHOGRAPHE : Sois extrêmement vigilant sur l'orthographe des marques (ex: 'Schell' et non 'Shell', 'Wavin' et non 'Vavin').
3. DOUBLONS : Si un code (ex: G-06) apparaît plusieurs fois pour des produits différents, extrais les deux.
4. SPÉCIFICATIONS : Note tous les détails techniques (DN, PN, matériaux, réglages, débits, dB).
5. AUCUNE HALLUCINATION : Si aucune marque n'est citée, mets "Non précisée". Ne pas inventer.
6. FORMAT : Réponds UNIQUEMENT en JSON.

FORMAT JSON :
{{
  "extractions": [
    {{
      "code": "Code EXACT (ex: A-01)",
      "produit_trouve": "Désignation complète dans le texte",
      "marque": "Marque(s) avec 'ou similaire' si présent",
      "modele": "Référence catalogue ou Modèle",
      "details": "Caractéristiques techniques exhaustives",
      "point_vigilance": "Normes, essais, exigences particulières"
    }}
  ]
}}
"""
    chunks = chunk_text(full_text)
    # On stocke une liste de résultats par code pour gérer les doublons
    final_results_accumulated = {code: [] for code in dictionnaire_produits.keys()}
    
    progress_bar = st.progress(0)
    for i, chunk in enumerate(chunks):
        try:
            response = groq_client.chat.completions.create(
                messages=[
                    {"role": "system", "content": system_prompt},
                    {"role": "user",   "content": f"Extrait du CCTP :\n\n{chunk}"}
                ],
                model=GROQ_MODEL,
                response_format={"type": "json_object"},
                temperature=0.0,
            )
            data = json.loads(response.choices[0].message.content)
            items = data.get("extractions", [])
            for item in items:
                code = str(item.get("code", "")).strip()
                if code in final_results_accumulated:
                    # Éviter les doublons exacts de texte au sein d'un même code
                    current_details = [x.get("details") for x in final_results_accumulated[code]]
                    if item.get("details") not in current_details:
                        final_results_accumulated[code].append(item)
        except Exception as e:
            st.warning(f"Erreur segment {i}: {e}")
        progress_bar.progress((i + 1) / len(chunks))
    
    # Post-traitement : on fusionne les résultats pour l'affichage si plusieurs trouvés
    final_results = {}
    for code, matches in final_results_accumulated.items():
        if not matches: continue
        if len(matches) == 1:
            final_results[code] = matches[0]
        else:
            # Fusion intelligente des doublons de code
            final_results[code] = {
                "produit_trouve": " / ".join(list(dict.fromkeys([m["produit_trouve"] for m in matches]))),
                "marque": " / ".join(list(dict.fromkeys([m["marque"] for m in matches]))),
                "modele": " / ".join(list(dict.fromkeys([m["modele"] for m in matches]))),
                "details": " | ".join(list(dict.fromkeys([m["details"] for m in matches]))),
                "point_vigilance": " | ".join(list(dict.fromkeys([m["point_vigilance"] for m in matches])))
            }
            
    return final_results, dictionnaire_produits

def create_report_excel(final_results, dictionnaire_produits):
    wb = Workbook()
    ws = wb.active
    ws.title = "Rapport Marques & Specs"
    
    hdr_font  = Font(name="Arial", bold=True, color="FFFFFF", size=10)
    hdr_fill  = PatternFill("solid", fgColor="2E4057")
    ok_fill   = PatternFill("solid", fgColor="D6F0D6")
    ko_fill   = PatternFill("solid", fgColor="FDECEA")
    alt_fill  = PatternFill("solid", fgColor="F2F4F7")
    cell_font = Font(name="Arial", size=9)
    border    = Border(bottom=Side(style="thin", color="D0D5DD"))
    center    = Alignment(horizontal="center", vertical="center")
    wrap      = Alignment(vertical="center", wrap_text=True)

    headers = ["Code Article", "Désignation", "Statut", "Produit trouvé (PDF)", "Marque", "Modèle", "Specs techniques", "Points de vigilance"]
    for col, h in enumerate(headers, 1):
        c = ws.cell(row=1, column=col, value=h)
        c.font = hdr_font
        c.fill = hdr_fill
        c.alignment = center
    
    for i, (code, meta) in enumerate(dictionnaire_produits.items(), start=2):
        result = final_results.get(code)
        statut = "✅ Trouvé" if result else "❌ Non trouvé"
        row_fill = ok_fill if result else ko_fill
        values = [code, meta["nom_net"], statut, 
                  result.get("produit_trouve", "—") if result else "—",
                  result.get("marque", "—") if result else "—",
                  result.get("modele", "—") if result else "—",
                  result.get("details", "—") if result else "—",
                  result.get("point_vigilance", "—") if result else "—"]
        for col, val in enumerate(values, 1):
            c = ws.cell(row=i, column=col, value=val)
            c.font = cell_font
            c.border = border
            c.fill = row_fill if col <= 3 else (alt_fill if i % 2 == 0 else PatternFill())
            c.alignment = center if col <= 3 else wrap
            
    for col, w in enumerate([14, 45, 12, 35, 20, 20, 50, 45], 1):
        ws.column_dimensions[ws.cell(1, col).column_letter].width = w
    
    output = io.BytesIO()
    wb.save(output)
    return output.getvalue()

# ─────────────────────────────────────────────────────────────────────────────
# STREAMLIT UI
# ─────────────────────────────────────────────────────────────────────────────

def main():
    st.set_page_config(page_title="GIDNA AI - Expert PFE", layout="wide", page_icon="🏗️")

    # Custom CSS for Premium Look
    st.markdown("""
        <style>
        .main {
            background-color: #f8f9fa;
        }
        .stButton>button {
            width: 100%;
            border-radius: 10px;
            height: 3em;
            background-color: #2E4057;
            color: white;
            transition: 0.3s;
        }
        .stButton>button:hover {
            background-color: #1a2a3a;
            border-color: #1a2a3a;
        }
        .stChatMessage {
            border-radius: 15px;
            padding: 10px;
            margin-bottom: 10px;
        }
        .report-section {
            background-color: white;
            padding: 20px;
            border-radius: 15px;
            box-shadow: 0 4px 6px rgba(0,0,0,0.1);
        }
        </style>
    """, unsafe_allow_html=True)

    # Sidebar
    with st.sidebar:
        st.image("https://via.placeholder.com/150x50?text=GIDNA+AI", width=150) # Replace with real logo if needed
        st.title("⚙️ Paramètres")
        api_key = st.text_input("Clé API Groq", value=GROQ_API_KEY_DEFAULT, type="password")
        st.info("Cette application utilise Groq pour une analyse ultra-rapide des documents techniques.")
        if st.button("🗑️ Réinitialiser la session"):
            st.session_state.clear()
            st.rerun()

    st.title("🏗️ GIDNA Expert - Extraction & Audit")
    
    # ── UPLOAD UNIQUE MULTI-FICHIERS ──
    st.markdown("### 📂 Téléversez vos fichiers de projet")
    st.caption("Glissez ici le **Descriptif (PDF/Word)**, le **RC (PDF/Word)** et le **Bordereau (Excel)**. L'application détecte automatiquement chaque fichier.")
    
    uploaded_files = st.file_uploader(
        "Sélectionnez tous les fichiers du dossier",
        type=["pdf", "docx", "xlsx", "xls"],
        accept_multiple_files=True,
        key="multi_upload"
    )

    # ── AUTO-DÉTECTION DES FICHIERS ──
    excel_file = None
    doc_file = None
    rc_file = None

    if uploaded_files:
        for f in uploaded_files:
            name_lower = f.name.lower()
            ext = name_lower.split(".")[-1]
            
            if ext in ("xlsx", "xls"):
                excel_file = f
            elif ext in ("pdf", "docx"):
                # Détection par nom de fichier
                if any(kw in name_lower for kw in ["rc", "reglement", "règlement", "consultation"]):
                    rc_file = f
                elif any(kw in name_lower for kw in ["descriptif", "cctp", "dce", "cpt", "desc"]):
                    doc_file = f
                else:
                    # Si pas de mot-clé : le plus gros PDF = descriptif, le plus petit = RC
                    if doc_file is None:
                        doc_file = f
                    elif rc_file is None:
                        # Comparer la taille : le plus gros est le descriptif
                        if f.size > doc_file.size:
                            rc_file = doc_file
                            doc_file = f
                        else:
                            rc_file = f

        # Affichage des fichiers détectés
        c1, c2, c3 = st.columns(3)
        with c1:
            if excel_file:
                st.success(f"📊 **Bordereau** : {excel_file.name}")
            else:
                st.warning("📊 Bordereau : non détecté")
        with c2:
            if doc_file:
                st.success(f"📄 **Descriptif** : {doc_file.name}")
            else:
                st.warning("📄 Descriptif : non détecté")
        with c3:
            if rc_file:
                st.success(f"⚖️ **RC** : {rc_file.name}")
            else:
                st.warning("⚖️ RC : non détecté")

    # ── PROCESSING DOCUMENTS ──
    if doc_file and "doc_text" not in st.session_state:
        with st.spinner("Lecture du descriptif..."):
            file_ext = doc_file.name.split(".")[-1].lower()
            if file_ext == "pdf":
                with open("temp_preview.pdf", "wb") as f:
                    f.write(doc_file.getbuffer())
                st.session_state.doc_text = extract_text_pdf("temp_preview.pdf")
                try:
                    with pdfplumber.open("temp_preview.pdf") as pdf:
                        page0 = pdf.pages[0]
                        img = page0.to_image(resolution=300)
                        st.session_state.cover_img = img.original
                except Exception:
                    pass
            elif file_ext == "docx":
                st.session_state.doc_text = docx2txt.process(doc_file)

    if rc_file and "rc_text" not in st.session_state:
        with st.spinner("Lecture du RC..."):
            file_ext = rc_file.name.split(".")[-1].lower()
            if file_ext == "pdf":
                with open("temp_rc.pdf", "wb") as f:
                    f.write(rc_file.getbuffer())
                st.session_state.rc_text = extract_text_pdf("temp_rc.pdf")
            elif file_ext == "docx":
                st.session_state.rc_text = docx2txt.process(rc_file)

    # Sidebar Preview
    if "cover_img" in st.session_state:
        with st.sidebar:
            st.divider()
            st.subheader("🖼️ Aperçu de la couverture")
            st.image(st.session_state.cover_img, use_container_width=True)

    # ── ONGLETS ──
    has_desc = "doc_text" in st.session_state
    has_rc = "rc_text" in st.session_state
    has_both = has_desc and has_rc

    tab_global, tab_excel, tab_chat = st.tabs([
        "📋 Synthèse Globale",
        "📊 Extraction Excel (Bordereau → Descriptif)",
        "💬 Chat Expert Q&A"
    ])

    # ── TAB 1: SYNTHÈSE GLOBALE (Unifiée ou séparées) ──
    with tab_global:
        if has_both:
            st.info("✅ Descriptif + RC détectés → Synthèse **unifiée** disponible (fusionne les 2 documents sans doublons).")
            
            synth_mode = st.radio(
                "Mode de synthèse :",
                ["🔗 Synthèse Unifiée (Descriptif + RC)", "📄 Descriptif seul", "⚖️ RC seul"],
                horizontal=True
            )
            
            if synth_mode == "🔗 Synthèse Unifiée (Descriptif + RC)":
                if st.button("🚀 Générer la Synthèse Unifiée", key="btn_unified"):
                    st_progress = st.progress(0)
                    st_status = st.empty()
                    
                    try:
                        client = Groq(api_key=api_key)
                        cover_img = st.session_state.get("cover_img")
                        unified = run_unified_synthesis(
                            st.session_state.doc_text,
                            st.session_state.rc_text,
                            client, cover_img,
                            progress_bar=st_progress,
                            status_text=st_status
                        )
                        
                        st_progress.progress(100)
                        st_status.success("✅ **Synthèse complète finalisée !**")
                        
                        st.session_state.unified_summary = unified
                        st.markdown(unified)
                        
                    except Exception as e:
                        st_status.error(f"Une erreur est survenue : {e}")
                        
                if "unified_summary" in st.session_state:
                    st.markdown(st.session_state.unified_summary)
                    try:
                        pdf_bytes = generate_pdf_report(
                            st.session_state.unified_summary,
                            cover_img=st.session_state.get("cover_img")
                        )
                        st.download_button(
                            label="📥 Télécharger la Synthèse Unifiée (PDF)",
                            data=pdf_bytes,
                            file_name="GIDNA_Synthese_Unifiee.pdf",
                            mime="application/pdf", key="dl_unified"
                        )
                    except Exception as e:
                        st.error(f"Erreur export PDF : {e}")

            elif synth_mode == "📄 Descriptif seul":
                if st.button("📝 Générer la Synthèse du Descriptif", key="btn_admin"):
                    with st.spinner("Analyse du descriptif..."):
                        client = Groq(api_key=api_key)
                        cover_img = st.session_state.get("cover_img")
                        admin_summary = run_admin_synthesis(st.session_state.doc_text, client, cover_img)
                        st.session_state.admin_summary = admin_summary
                        st.markdown(admin_summary)

                if "admin_summary" in st.session_state:
                    st.markdown(st.session_state.admin_summary)
                    try:
                        pdf_bytes = generate_pdf_report(
                            st.session_state.admin_summary,
                            cover_img=st.session_state.get("cover_img")
                        )
                        st.download_button(
                            label="📥 Télécharger la Synthèse Administrative (PDF)",
                            data=pdf_bytes,
                            file_name="GIDNA_Synthese_Administrative.pdf",
                            mime="application/pdf", key="dl_admin"
                        )
                    except Exception as e:
                        st.error(f"Erreur export PDF : {e}")

            elif synth_mode == "⚖️ RC seul":
                if st.button("⚖️ Générer la Synthèse du RC", key="btn_rc"):
                    with st.spinner("Analyse du RC..."):
                        client = Groq(api_key=api_key)
                        rc_summary = run_rc_synthesis(st.session_state.rc_text, client)
                        st.session_state.rc_summary = rc_summary
                        st.markdown(rc_summary)

                if "rc_summary" in st.session_state:
                    st.markdown(st.session_state.rc_summary)
                    try:
                        pdf_bytes = generate_pdf_report(st.session_state.rc_summary)
                        st.download_button(
                            label="📥 Télécharger la Synthèse du RC (PDF)",
                            data=pdf_bytes,
                            file_name="GIDNA_Synthese_RC.pdf",
                            mime="application/pdf", key="dl_rc"
                        )
                    except Exception as e:
                        st.error(f"Erreur export PDF : {e}")

        elif has_desc:
            st.info("📄 Seul le descriptif est chargé. Ajoutez le RC pour débloquer la synthèse unifiée.")
            if st.button("📝 Générer la Synthèse du Descriptif", key="btn_admin_only"):
                with st.spinner("Analyse du descriptif..."):
                    client = Groq(api_key=api_key)
                    cover_img = st.session_state.get("cover_img")
                    admin_summary = run_admin_synthesis(st.session_state.doc_text, client, cover_img)
                    st.session_state.admin_summary = admin_summary
                    st.markdown(admin_summary)
            if "admin_summary" in st.session_state:
                st.markdown(st.session_state.admin_summary)

        elif has_rc:
            st.info("⚖️ Seul le RC est chargé. Ajoutez le descriptif pour débloquer la synthèse unifiée.")
            if st.button("⚖️ Générer la Synthèse du RC", key="btn_rc_only"):
                with st.spinner("Analyse du RC..."):
                    client = Groq(api_key=api_key)
                    rc_summary = run_rc_synthesis(st.session_state.rc_text, client)
                    st.session_state.rc_summary = rc_summary
                    st.markdown(rc_summary)
            if "rc_summary" in st.session_state:
                st.markdown(st.session_state.rc_summary)
        else:
            st.warning("📂 Téléversez au moins un descriptif ou un RC pour commencer.")

    # ── TAB 2: EXTRACTION EXCEL (Bordereau → Descriptif) ──
    with tab_excel:
        if excel_file and has_desc:
            st.info("📊 Bordereau + Descriptif détectés → Extraction automatique des produits.")
            if st.button("🚀 Lancer l'Extraction Excel", key="btn_excel"):
                try:
                    client = Groq(api_key=api_key)
                    
                    st.write("🔍 **Étape 1 : Nettoyage du Bordereau...**")
                    df_cleaned = process_excel_bordereau(excel_file)
                    st.dataframe(df_cleaned.head(), use_container_width=True)
                    st.write(f"✅ {len(df_cleaned)} articles identifiés.")
                    
                    st.write("🤖 **Étape 2 : Analyse IA via Groq...**")
                    results, dict_prod = run_ia_synthesis(df_cleaned, st.session_state.doc_text, client)
                    
                    st.write("💾 **Étape 3 : Génération du Rapport...**")
                    report_data = create_report_excel(results, dict_prod)
                    
                    st.success("🎉 Extraction terminée !")
                    
                    st.download_button(
                        label="📥 Télécharger le Rapport Excel",
                        data=report_data,
                        file_name="GIDNA_Rapport_Synthese.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        key="dl_excel"
                    )
                    
                    st.subheader("Aperçu des résultats")
                    st.json(list(results.values())[:5])
                    
                except Exception as e:
                    st.error(f"Une erreur est survenue : {e}")
        elif excel_file and not has_desc:
            st.warning("⚠️ Bordereau chargé mais il manque le **Descriptif** pour lancer l'extraction.")
        elif has_desc and not excel_file:
            st.warning("⚠️ Descriptif chargé mais il manque le **Bordereau (Excel)** pour lancer l'extraction.")
        else:
            st.warning("📂 Chargez le **Bordereau (Excel)** et le **Descriptif (PDF/Word)** pour activer cette fonctionnalité.")

    # ── TAB 3: CHAT EXPERT Q&A (Multi-documents) ──
    with tab_chat:
        if "messages" not in st.session_state:
            st.session_state.messages = []

        # Show which documents are available for Q&A
        if has_desc or has_rc:
            sources = []
            if has_desc: sources.append("📄 Descriptif")
            if has_rc: sources.append("⚖️ RC")
            st.caption(f"🔎 Documents disponibles pour le Q&A : {' + '.join(sources)}")

        for message in st.session_state.messages:
            with st.chat_message(message["role"]):
                st.markdown(message["content"])

        if has_desc or has_rc:
            placeholder = "Posez une question sur le descriptif"
            if has_both:
                placeholder = "Posez une question sur le descriptif et/ou le RC..."
            elif has_rc:
                placeholder = "Posez une question sur le RC..."

            if prompt := st.chat_input(placeholder):
                st.session_state.messages.append({"role": "user", "content": prompt})
                with st.chat_message("user"):
                    st.markdown(prompt)

                with st.chat_message("assistant"):
                    with st.spinner("Analyse en cours..."):
                        try:
                            client = Groq(api_key=api_key)
                            # Combine both documents for search
                            full_text = ""
                            if has_desc:
                                full_text += "=== DESCRIPTIF TECHNIQUE ===\n" + st.session_state.doc_text
                            if has_rc:
                                full_text += "\n\n=== RÈGLEMENT DE CONSULTATION ===\n" + st.session_state.rc_text

                            is_identity_q = any(kw in prompt.lower() for kw in [
                                "projet", "nom", "maître", "ouvrage", "client",
                                "moa", "moe", "architecte", "bureau", "étude",
                                "intervenant", "logo"
                            ])
                            cover_img = st.session_state.get("cover_img")

                            if is_identity_q:
                                text_context = full_text[:12000]
                                prompt_enhanced = (
                                    "Tu as accès au DESCRIPTIF TECHNIQUE et au RÈGLEMENT DE CONSULTATION.\n"
                                    "RÉPONDS UNIQUEMENT À PARTIR DU TEXTE FOURNI. SI L'INFO N'EST PAS PRÉSENTE, DIS 'INCONNU'.\n"
                                    f"Précise la source (Descriptif ou RC).\n\nQuestion : {prompt}"
                                )
                                
                                if cover_img:
                                    buffered = io.BytesIO()
                                    cover_img.save(buffered, format="PNG")
                                    img_b64 = base64.b64encode(buffered.getvalue()).decode('utf-8')
                                    response = client.chat.completions.create(
                                        messages=[{"role": "user", "content": [
                                            {"type": "text", "text": f"{prompt_enhanced}\n\nEXTRAITS :\n{text_context}"},
                                            {"type": "image_url", "image_url": {"url": f"data:image/png;base64,{img_b64}"}}
                                        ]}],
                                        model=VISION_MODEL, temperature=0.0,
                                    )
                                else:
                                    response = client.chat.completions.create(
                                        messages=[{"role": "user", "content": f"{prompt_enhanced}\n\nCONTEXTE :\n{text_context}"}],
                                        model=GROQ_MODEL, temperature=0.0,
                                    )
                            else:
                                stop_words = {"quelles", "sont", "les", "pour", "dans", "avec",
                                              "descriptif", "spécifications", "détaillées",
                                              "donne", "moi", "tout", "quel", "est", "qui"}
                                keywords = [kw.lower() for kw in prompt.split() if len(kw) >= 3 and kw.lower() not in stop_words]
                                if not keywords:
                                    keywords = [kw.lower() for kw in prompt.split() if len(kw) >= 2]

                                text_chunks = chunk_text(full_text, chunk_size=4000, overlap=500)
                                relevant_chunks = []
                                for i, chunk in enumerate(text_chunks):
                                    match_count = sum(1 for kw in keywords if kw in chunk.lower())
                                    if i == 0 and is_identity_q: match_count += 20
                                    if match_count > 0: relevant_chunks.append((match_count, chunk))
                                
                                relevant_chunks.sort(key=lambda x: x[0], reverse=True)
                                context_to_send = "\n".join([c[1] for c in relevant_chunks[:3]])
                                if not context_to_send: context_to_send = "\n".join(text_chunks[:2])

                                sys_msg = (
                                    "Tu es l'ingénieur conseil expert de GIDNA. Tu as accès au Descriptif technique "
                                    "et au Règlement de Consultation. Précise toujours la source de l'info (Descriptif ou RC)."
                                )
                                response = client.chat.completions.create(
                                    messages=[
                                        {"role": "system", "content": sys_msg},
                                        {"role": "user", "content": f"Extraits des documents :\n{context_to_send}\n\nQuestion: {prompt}"}
                                    ],
                                    model=GROQ_MODEL, temperature=0.1,
                                )
                            
                            answer = response.choices[0].message.content
                            st.markdown(answer)
                            st.session_state.messages.append({"role": "assistant", "content": answer})
                        except Exception as e:
                            st.error(f"Erreur Chatbot: {e}")
        else:
            st.info("📂 Chargez au moins un document (Descriptif ou RC) pour activer le chat expert.")

if __name__ == "__main__":
    main()

