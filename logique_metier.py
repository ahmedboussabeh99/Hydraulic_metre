"""
=============================================================================
Module : logique_metier.py
Role   : Calcul du metre des pieces speciales a partir de l'inventaire
         et de la nomenclature.
=============================================================================
"""

import pandas as pd


def calculer_metre(df_inventaire, nomenclature):
    """
    Genere le tableau de metre detaille a partir de l'inventaire.

    Pour chaque ligne d'inventaire :
      1. Recupere la nomenclature du type d'ouvrage
      2. Multiplie les quantites unitaires par le nombre d'ouvrages
      3. Restitue DN et PN issus de l'inventaire

    Retourne un DataFrame : Planche | Type_ouvrage | Designation | Unite | DN | PN | Quantite
    """
    lignes = []

    for _, row in df_inventaire.iterrows():
        type_ouvrage = str(row.get("Type_ouvrage", "")).strip().lower()
        dn     = row.get("DN", 0)
        pn     = row.get("PN", 16)
        nombre = row.get("Nombre", 1)
        planche = row.get("Planche", "")

        if type_ouvrage not in nomenclature:
            continue
        if pd.isna(nombre) or nombre <= 0:
            continue

        for piece in nomenclature[type_ouvrage]["pieces"]:
            lignes.append({
                "Planche":      planche,
                "Type_ouvrage": type_ouvrage,
                "Designation":  piece["designation"],
                "Unite":        piece["unite"],
                "DN":           int(dn)     if not pd.isna(dn)     else 0,
                "PN":           int(pn)     if not pd.isna(pn)     else 0,
                "Quantite":     piece["quantite_base"] * nombre,
            })

    if not lignes:
        return pd.DataFrame(columns=["Planche","Type_ouvrage","Designation","Unite","DN","PN","Quantite"])

    return pd.DataFrame(lignes)


def metre_global(df_metre):
    """Regroupe le metre toutes planches confondues."""
    if df_metre.empty:
        return df_metre
    return (
        df_metre
        .groupby(["Designation","Unite","DN","PN"], as_index=False)["Quantite"]
        .sum()
        .sort_values(["DN","Designation"])
        .reset_index(drop=True)
    )


def metre_par_planche(df_metre):
    """Regroupe le metre par planche (lot)."""
    if df_metre.empty:
        return df_metre
    return (
        df_metre
        .groupby(["Planche","Designation","Unite","DN","PN"], as_index=False)["Quantite"]
        .sum()
        .sort_values(["Planche","DN","Designation"])
        .reset_index(drop=True)
    )


def metre_par_type_ouvrage(df_metre):
    """Regroupe le metre par type d'ouvrage."""
    if df_metre.empty:
        return df_metre
    return (
        df_metre
        .groupby(["Type_ouvrage","Designation","Unite","DN","PN"], as_index=False)["Quantite"]
        .sum()
        .sort_values(["Type_ouvrage","DN","Designation"])
        .reset_index(drop=True)
    )


def statistiques_inventaire(df_inventaire, nomenclature):
    """Retourne des statistiques de base sur l'inventaire."""
    types_valides = df_inventaire["Type_ouvrage"].isin(nomenclature.keys())
    return {
        "nb_planches":        df_inventaire["Planche"].nunique(),
        "nb_ouvrages_total":  int(df_inventaire.loc[types_valides, "Nombre"].sum()),
        "nb_types_distincts": int(types_valides.sum()),
        "types_presents":     sorted(df_inventaire.loc[types_valides, "Type_ouvrage"].unique().tolist()),
        "dn_distincts":       sorted(df_inventaire.loc[types_valides, "DN"].dropna().astype(int).unique().tolist()),
    }
