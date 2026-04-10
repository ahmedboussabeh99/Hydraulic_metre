"""
=============================================================================
Application : app.py  (point d'entree Streamlit)
Titre       : Metre Automatique des Ouvrages Hydrauliques

Lancement   : streamlit run app.py
=============================================================================
"""

import sys
import os
import importlib.util

# ---------------------------------------------------------------------------
# FIX PATH WINDOWS — methode robuste avec importlib
# Fonctionne meme quand Streamlit reinitialise sys.path (Windows / Python 3.13)
# ---------------------------------------------------------------------------

# Dossier contenant ce fichier app.py = racine du projet
_ROOT = os.path.dirname(os.path.abspath(__file__))

# S'assurer que la racine est dans sys.path (en position 0)
if _ROOT not in sys.path:
    sys.path.insert(0, _ROOT)

# Forcer le repertoire de travail = racine du projet
os.chdir(_ROOT)


def _importer_module(nom_module, chemin_relatif):
    """
    Importe un module Python par son chemin absolu.
    Contourne les problemes de sys.path sur Windows / Streamlit.
    """
    chemin_absolu = os.path.join(_ROOT, chemin_relatif)
    spec   = importlib.util.spec_from_file_location(nom_module, chemin_absolu)
    module = importlib.util.module_from_spec(spec)
    sys.modules[nom_module] = module
    spec.loader.exec_module(module)
    return module


# Chargement explicite des modules internes
_gd  = _importer_module("modules.gestion_donnees", os.path.join("modules", "gestion_donnees.py"))
_lm  = _importer_module("modules.logique_metier",  os.path.join("modules", "logique_metier.py"))
_ex  = _importer_module("modules.export_excel",    os.path.join("modules", "export_excel.py"))

# Fonctions exposees depuis chaque module
charger_nomenclature        = _gd.charger_nomenclature
charger_inventaire_excel    = _gd.charger_inventaire_excel
charger_inventaire_dataframe= _gd.charger_inventaire_dataframe
valider_inventaire          = _gd.valider_inventaire
creer_inventaire_vide       = _gd.creer_inventaire_vide
sauvegarder_nomenclature    = _gd.sauvegarder_nomenclature

calculer_metre              = _lm.calculer_metre
metre_global                = _lm.metre_global
metre_par_planche           = _lm.metre_par_planche
metre_par_type_ouvrage      = _lm.metre_par_type_ouvrage
statistiques_inventaire     = _lm.statistiques_inventaire

exporter_excel              = _ex.exporter_excel

# ---------------------------------------------------------------------------

import streamlit as st
import pandas as pd
from datetime import datetime


# ---------------------------------------------------------------------------
# Configuration Streamlit
# ---------------------------------------------------------------------------
st.set_page_config(
    page_title="Metre Hydraulique",
    page_icon="🔧",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown("""
<style>
    .main-header {
        background: linear-gradient(135deg, #1a3a5c 0%, #2e75b6 100%);
        color: white; padding: 1.5rem 2rem; border-radius: 10px;
        margin-bottom: 1.5rem; box-shadow: 0 4px 15px rgba(0,0,0,0.2);
    }
    .main-header h1 { color: white; margin: 0; font-size: 1.8rem; }
    .main-header p  { color: #b8d4f0; margin: 0.3rem 0 0 0; font-size: 0.9rem; }
    .stat-card {
        background: linear-gradient(135deg, #2e75b6, #1a3a5c);
        color: white; padding: 1rem; border-radius: 8px;
        text-align: center; box-shadow: 0 3px 10px rgba(0,0,0,0.15);
    }
    .stat-number { font-size: 2rem; font-weight: bold; }
    .stat-label  { font-size: 0.75rem; opacity: 0.85; margin-top: 0.2rem; }
</style>
""", unsafe_allow_html=True)

st.markdown("""
<div class="main-header">
    <h1>🔧 Metre Automatique des Ouvrages Hydrauliques</h1>
    <p>Generation automatique du metre des pieces speciales a partir de l'inventaire AEP</p>
</div>
""", unsafe_allow_html=True)


# ---------------------------------------------------------------------------
# Chargement de la nomenclature (mis en cache)
# ---------------------------------------------------------------------------
@st.cache_data
def get_nomenclature():
    return charger_nomenclature()

try:
    nomenclature = get_nomenclature()
except FileNotFoundError as e:
    st.error(f"❌ Fichier nomenclature introuvable : {e}")
    st.info(f"Repertoire courant : {os.getcwd()}")
    st.stop()


# ---------------------------------------------------------------------------
# Barre laterale
# ---------------------------------------------------------------------------
with st.sidebar:
    st.markdown("## ⚙️ Parametres")
    nom_projet = st.text_input("📁 Nom du projet / reseau", value="Reseau AEP")

    st.markdown("---")
    st.markdown("## 📥 Saisie de l'inventaire")
    mode_saisie = st.radio("Mode de saisie", ["📄 Import Excel", "✏️ Saisie manuelle"])

    st.markdown("---")
    st.markdown("## ℹ️ Types d'ouvrages disponibles")
    for nom, info in nomenclature.items():
        st.markdown(f"• **{nom.capitalize()}** — {info['description']}")

    st.markdown("---")
    if st.button("📝 Editer la nomenclature", use_container_width=True):
        st.session_state["show_nomenclature_editor"] = not st.session_state.get("show_nomenclature_editor", False)


# ---------------------------------------------------------------------------
# Session state
# ---------------------------------------------------------------------------
if "df_inventaire" not in st.session_state:
    st.session_state["df_inventaire"] = None
if "df_metre" not in st.session_state:
    st.session_state["df_metre"] = None


# ===========================================================================
# ETAPE 1 : Saisie de l'inventaire
# ===========================================================================
st.markdown("## 📋 Étape 1 — Saisie de l'inventaire")

if mode_saisie == "📄 Import Excel":
    col1, col2 = st.columns([2, 1])
    with col1:
        fichier = st.file_uploader(
            "Importer un fichier Excel (.xlsx)",
            type=["xlsx"],
            help="Colonnes attendues : Planche, Type_ouvrage, DN, PN, Nombre",
        )
    with col2:
        st.markdown("**Format attendu**")
        st.dataframe(
            pd.DataFrame({
                "Planche": ["PL-01"], "Type_ouvrage": ["ventouse"],
                "DN": [200], "PN": [16], "Nombre": [2],
            }),
            use_container_width=True, hide_index=True,
        )

    if fichier:
        try:
            df_inv = charger_inventaire_excel(fichier)
            st.session_state["df_inventaire"] = df_inv
            st.success(f"✅ Fichier charge : {len(df_inv)} ligne(s)")
        except Exception as e:
            st.error(f"❌ Erreur de lecture : {e}")

else:
    types_disponibles = list(nomenclature.keys())
    df_init = st.session_state.get("df_inventaire") or creer_inventaire_vide(5)

    df_edite = st.data_editor(
        df_init,
        num_rows="dynamic",
        column_config={
            "Planche":      st.column_config.TextColumn("Planche"),
            "Type_ouvrage": st.column_config.SelectboxColumn("Type d'ouvrage", options=types_disponibles),
            "DN":           st.column_config.NumberColumn("DN (mm)", min_value=25, max_value=2000, step=25),
            "PN":           st.column_config.NumberColumn("PN (bar)", min_value=6, max_value=40, step=2),
            "Nombre":       st.column_config.NumberColumn("Nombre", min_value=1, step=1),
            "Remarques":    st.column_config.TextColumn("Remarques"),
        },
        use_container_width=True,
    )

    if st.button("✅ Valider la saisie", type="primary"):
        st.session_state["df_inventaire"] = charger_inventaire_dataframe(df_edite)
        st.success("Inventaire mis a jour.")


# Affichage + validation
if st.session_state["df_inventaire"] is not None:
    df_inventaire = st.session_state["df_inventaire"]
    erreurs = valider_inventaire(df_inventaire, nomenclature)
    if erreurs:
        with st.expander(f"⚠️ {len(erreurs)} probleme(s) detecte(s)", expanded=True):
            for e in erreurs:
                st.warning(e)
    else:
        st.success("✅ Inventaire valide — aucun probleme detecte.")

    with st.expander("👁️ Apercu de l'inventaire", expanded=False):
        st.dataframe(df_inventaire, use_container_width=True, hide_index=True)


# ===========================================================================
# ETAPE 2 : Calcul du metre
# ===========================================================================
st.markdown("---")
st.markdown("## ⚙️ Étape 2 — Calcul du metre")

if st.session_state["df_inventaire"] is not None:
    col_btn, col_info = st.columns([1, 3])
    with col_btn:
        if st.button("🔄 Calculer le metre", type="primary", use_container_width=True):
            df_m = calculer_metre(st.session_state["df_inventaire"], nomenclature)
            st.session_state["df_metre"] = df_m
            st.rerun()
    with col_info:
        st.info("Cliquez sur **Calculer le metre** pour lancer la generation automatique.")
else:
    st.warning("⚠️ Veuillez d'abord charger ou saisir un inventaire (Etape 1).")


# ===========================================================================
# ETAPE 3 : Resultats
# ===========================================================================
if st.session_state.get("df_metre") is not None and not st.session_state["df_metre"].empty:

    df_metre   = st.session_state["df_metre"]
    df_inv     = st.session_state["df_inventaire"]
    df_glob    = metre_global(df_metre)
    df_planche = metre_par_planche(df_metre)
    df_type    = metre_par_type_ouvrage(df_metre)
    stats      = statistiques_inventaire(df_inv, nomenclature)

    st.markdown("---")
    st.markdown("## 📊 Resultats du metre")

    # Statistiques rapides
    c1, c2, c3, c4, c5 = st.columns(5)
    for col, label, val in zip(
        [c1, c2, c3, c4, c5],
        ["Planches", "Ouvrages total", "Types distincts", "References", "Unites totales"],
        [stats["nb_planches"], stats["nb_ouvrages_total"], stats["nb_types_distincts"],
         len(df_glob), int(df_glob["Quantite"].sum()) if not df_glob.empty else 0],
    ):
        col.markdown(
            f'<div class="stat-card"><div class="stat-number">{val}</div>'
            f'<div class="stat-label">{label}</div></div>',
            unsafe_allow_html=True,
        )

    st.markdown("<br>", unsafe_allow_html=True)

    tab1, tab2, tab3 = st.tabs(["🌐 Metre Global", "📁 Par Planche", "🔧 Par Type d'ouvrage"])

    with tab1:
        st.dataframe(
            df_glob.style.background_gradient(subset=["Quantite"], cmap="Blues"),
            use_container_width=True, hide_index=True, height=400,
        )
        st.markdown(f"**Total unites : {int(df_glob['Quantite'].sum())}**")

    with tab2:
        options = ["Toutes"] + sorted(df_planche["Planche"].unique().tolist())
        choix   = st.selectbox("Filtrer par planche", options)
        df_aff  = df_planche if choix == "Toutes" else df_planche[df_planche["Planche"] == choix]
        st.dataframe(df_aff, use_container_width=True, hide_index=True, height=400)

    with tab3:
        options_t = ["Tous"] + sorted(df_type["Type_ouvrage"].unique().tolist())
        choix_t   = st.selectbox("Filtrer par type", options_t)
        df_aff_t  = df_type if choix_t == "Tous" else df_type[df_type["Type_ouvrage"] == choix_t]
        st.dataframe(df_aff_t, use_container_width=True, hide_index=True, height=400)

    # Export Excel
    st.markdown("---")
    st.markdown("## 📥 Export Excel")
    col_e1, col_e2 = st.columns([2, 1])
    with col_e1:
        nom_fichier = st.text_input(
            "Nom du fichier",
            value=f"metre_{nom_projet.replace(' ','_')}_{datetime.now().strftime('%Y%m%d')}.xlsx",
        )
    with col_e2:
        st.markdown("<br>", unsafe_allow_html=True)
        try:
            excel_bytes = exporter_excel(
                df_metre, df_glob, df_planche, df_type, df_inv, nom_projet
            )
            st.download_button(
                label="📥 Telecharger le fichier Excel",
                data=excel_bytes,
                file_name=nom_fichier,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                use_container_width=True,
            )
        except Exception as e:
            st.error(f"Erreur export : {e}")


# ===========================================================================
# Editeur de nomenclature
# ===========================================================================
if st.session_state.get("show_nomenclature_editor"):
    st.markdown("---")
    st.markdown("## 📝 Editeur de nomenclature")
    st.warning("Toute modification sera sauvegardee dans data/nomenclature.json")

    type_sel = st.selectbox("Type d'ouvrage a editer", list(nomenclature.keys()))
    if type_sel:
        pieces_df  = pd.DataFrame(nomenclature[type_sel]["pieces"])
        pieces_edit = st.data_editor(
            pieces_df, num_rows="dynamic",
            column_config={
                "designation":   st.column_config.TextColumn("Designation"),
                "unite":         st.column_config.SelectboxColumn("Unite", options=["U","ML","M3","JEU","KG"]),
                "quantite_base": st.column_config.NumberColumn("Qte unitaire", min_value=0.1, step=0.5),
            },
            use_container_width=True,
        )
        if st.button("💾 Sauvegarder"):
            nomenclature[type_sel]["pieces"] = pieces_edit.to_dict(orient="records")
            sauvegarder_nomenclature(nomenclature)
            st.success("✅ Nomenclature sauvegardee.")
            st.cache_data.clear()
            st.rerun()

# ---------------------------------------------------------------------------
# Footer
# ---------------------------------------------------------------------------
st.markdown("---")
st.markdown("""
<div style="text-align:center;color:#888;font-size:0.8rem;">
    🔧 Application Metre Hydraulique — Python &amp; Streamlit | v1.1 (path-fix)
</div>
""", unsafe_allow_html=True)
