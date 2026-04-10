"""
=============================================================================
Module : gestion_donnees.py
Role   : Chargement, validation et normalisation des donnees
         (nomenclature JSON + inventaire Excel ou saisi manuellement)
=============================================================================
"""

import json
import os
import pandas as pd
from pathlib import Path

# ---------------------------------------------------------------------------
# Chemin vers la nomenclature (relatif a CE fichier)
# ---------------------------------------------------------------------------
BASE_DIR          = Path(__file__).resolve().parent.parent
NOMENCLATURE_PATH = BASE_DIR / "data" / "nomenclature.json"


def charger_nomenclature(chemin=None):
    """
    Charge le fichier JSON de nomenclature des pieces speciales.
    Retourne un dictionnaire : {type_ouvrage: {description, pieces[]}}.
    """
    if chemin is None:
        chemin = NOMENCLATURE_PATH
    chemin = Path(chemin)
    if not chemin.exists():
        raise FileNotFoundError(f"Fichier nomenclature introuvable : {chemin}")
    with open(chemin, "r", encoding="utf-8") as f:
        return json.load(f)


def sauvegarder_nomenclature(nomenclature, chemin=None):
    """Sauvegarde la nomenclature modifiee dans le fichier JSON."""
    if chemin is None:
        chemin = NOMENCLATURE_PATH
    chemin = Path(chemin)
    chemin.parent.mkdir(parents=True, exist_ok=True)
    with open(chemin, "w", encoding="utf-8") as f:
        json.dump(nomenclature, f, ensure_ascii=False, indent=2)


# ---------------------------------------------------------------------------
# Colonnes attendues dans l'inventaire
# ---------------------------------------------------------------------------
COLONNES_REQUISES = ["Planche", "Type_ouvrage", "DN", "PN", "Nombre"]


def charger_inventaire_excel(chemin_fichier):
    """Charge un inventaire depuis un fichier Excel (.xlsx)."""
    chemin_fichier = Path(chemin_fichier)
    if not chemin_fichier.exists():
        raise FileNotFoundError(f"Fichier inventaire introuvable : {chemin_fichier}")
    df = pd.read_excel(chemin_fichier)
    return _normaliser_inventaire(df)


def charger_inventaire_dataframe(df):
    """Normalise un DataFrame inventaire fourni directement (ex: depuis Streamlit)."""
    return _normaliser_inventaire(df.copy())


def _normaliser_inventaire(df):
    """Nettoie les noms de colonnes et convertit les types."""
    df.columns = [c.strip().replace(" ", "_") for c in df.columns]
    if "Type_ouvrage" in df.columns:
        df["Type_ouvrage"] = df["Type_ouvrage"].astype(str).str.strip().str.lower()
    for col in ["DN", "PN", "Nombre"]:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce")
    return df


def valider_inventaire(df, nomenclature):
    """
    Verifie la coherence du tableau d'inventaire.
    Retourne une liste d'erreurs (vide si tout est OK).
    """
    erreurs = []
    for col in COLONNES_REQUISES:
        if col not in df.columns:
            erreurs.append(f"Colonne manquante : '{col}'")
    if erreurs:
        return erreurs

    for i, row in df.iterrows():
        ligne = f"Ligne {i + 2}"
        if pd.isna(row.get("DN")) or row.get("DN", 0) <= 0:
            erreurs.append(f"{ligne} : DN invalide ou manquant (Planche={row.get('Planche')})")
        if pd.isna(row.get("PN")) or row.get("PN", 0) <= 0:
            erreurs.append(f"{ligne} : PN invalide ou manquant (Planche={row.get('Planche')})")
        if pd.isna(row.get("Nombre")) or row.get("Nombre", 0) <= 0:
            erreurs.append(f"{ligne} : Nombre invalide (Planche={row.get('Planche')})")
        type_ouvrage = str(row.get("Type_ouvrage", "")).strip().lower()
        if type_ouvrage and type_ouvrage not in nomenclature:
            erreurs.append(
                f"{ligne} : Type inconnu '{type_ouvrage}' "
                f"(disponibles : {', '.join(nomenclature.keys())})"
            )
    return erreurs


def creer_inventaire_vide(n_lignes=5):
    """Retourne un DataFrame vide avec la structure attendue."""
    return pd.DataFrame({
        "Planche":      [""] * n_lignes,
        "Type_ouvrage": [""] * n_lignes,
        "DN":           [0]  * n_lignes,
        "PN":           [16] * n_lignes,
        "Nombre":       [1]  * n_lignes,
        "Remarques":    [""] * n_lignes,
    })
