import streamlit as st
import google.generativeai as genai
import json
import time
from pypdf import PdfReader
import docx2txt 

# --- CONFIGURATION API ---
# Utilise ta clé générée sur aistudio.google.com
GOOGLE_API_KEY = "AIzaSyBvBFX6xL_l5sOfTcvv_w24nWnFkKocJQE" 
genai.configure(api_key=GOOGLE_API_KEY)

# Noms des modèles standards en mars 2026
MODEL_BRUT = 'gemini-2.5-flash' 

# --- CONFIGURATION PAGE ---
st.set_page_config(page_title="GIDNA Agent 1 - Ultra Précision 2026", layout="wide")

if "messages" not in st.session_state: 
    st.session_state.messages = []

# --- SIDEBAR ---
with st.sidebar:
    st.title("🏗️ GIDNA Intelligence")
    st.write(f"**Moteur :** `Gemini 2.5 Flash`")
    if st.button("🗑️ Réinitialiser l'audit"):
        for key in list(st.session_state.keys()): del st.session_state[key]
        st.rerun()
    st.divider()
    st.info("Ce mode 'Long Context' analyse l'intégralité du CCTP pour identifier marques et diamètres sans erreur.")

# --- INTERFACE PRINCIPALE ---
st.title("🚀 Agent 1 : Audit Expert (PDF/Word)")

up_file = st.file_uploader("📂 Charger le Cahier des Charges", type=["pdf", "docx"])

if up_file:
    if "full_text" not in st.session_state:
        with st.spinner("Lecture intégrale du document (100+ pages)..."):
            file_ext = up_file.name.split(".")[-1].lower()
            text = ""
            if file_ext == "pdf":
                reader = PdfReader(up_file)
                for i, page in enumerate(reader.pages):
                    p_text = page.extract_text()
                    if p_text: text += f"\n[PAGE {i+1}]\n{p_text}"
            elif file_ext == "docx":
                text = docx2txt.process(up_file)
            
            st.session_state.full_text = text
            st.success(f"✅ {up_file.name} analysé.")

    # Affichage historique
    for msg in st.session_state.messages:
        with st.chat_message(msg["role"]): st.write(msg["content"])

    if query := st.chat_input("Ex: Liste exhaustive des diamètres et marques RIA"):
        st.session_state.messages.append({"role": "user", "content": query})
        with st.chat_message("user"): st.write(query)

        # Prompt d'Ingénierie GIDNA (Zéro résumé)
        prompt = f"""Tu es l'ingénieur conseil de GIDNA. Analyse ce document :
        
        CONTENU COMPLET :
        {st.session_state.full_text}
        
        QUESTION :
        {query}
        
        RÈGLES D'AUDIT :
        1. MARQUE : Identifie la marque de référence en début d'article.
        2. EXHAUSTIVITÉ : Ne résume jamais. Cite TOUS les diamètres mentionnés (ex: D63 à D20).
        3. CLOISONNEMENT : Sépare bien les lots techniques.
        4. RÉPONSE : Technique et structurée par puces."""

        with st.spinner("L'IA 2.5 analyse le document..."):
            try:
                # Tentative avec Gemini 2.5 Flash
                model = genai.GenerativeModel(MODEL_BRUT)
                response = model.generate_content(prompt)
                answer = response.text
                
                with st.chat_message("assistant"):
                    st.write(answer)
                
                # --- SAUVEGARDE SYSTÉMATIQUE [2026-03-02] ---
                log = {"doc": up_file.name, "q": query, "r": answer, "model": MODEL_BRUT}
                with open("JOURNAL_AUDIT_GIDNA_2026.json", "a", encoding="utf-8") as f:
                    json.dump(log, f, indent=4, ensure_ascii=False); f.write("\n")
                
                st.session_state.messages.append({"role": "assistant", "content": answer})

            except Exception as e:
                st.error(f"Erreur : {e}")
                st.info("Conseil : Vérifie dans AI Studio si 'gemini-2.5-flash' est bien activé pour ta clé.")