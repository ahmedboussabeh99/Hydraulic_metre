"""
=============================================================================
Module : export_excel.py
Role   : Export des resultats de metre vers un fichier Excel (.xlsx)
         avec mise en forme professionnelle.
=============================================================================
"""

import io
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from datetime import datetime

# Palette de couleurs
BLEU_TITRE  = "1A3A5C"
BLEU_HEADER = "2E75B6"
BLEU_CLAIR  = "D6E4F0"
BLANC       = "FFFFFF"
GRIS_TOTAL  = "D9D9D9"


def _border_thin():
    side = Side(style="thin", color="BFBFBF")
    return Border(left=side, right=side, top=side, bottom=side)


def _cellule_titre(ws, valeur, ligne, col_debut, col_fin, taille=13):
    ws.merge_cells(start_row=ligne, start_column=col_debut,
                   end_row=ligne,   end_column=col_fin)
    cell = ws.cell(row=ligne, column=col_debut, value=valeur)
    cell.font      = Font(bold=True, color=BLANC, size=taille, name="Calibri")
    cell.fill      = PatternFill("solid", fgColor=BLEU_TITRE)
    cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[ligne].height = 22


def _ecrire_en_tetes(ws, colonnes, ligne):
    for j, col in enumerate(colonnes, start=1):
        c = ws.cell(row=ligne, column=j, value=col)
        c.font      = Font(bold=True, color=BLANC, name="Calibri", size=10)
        c.fill      = PatternFill("solid", fgColor=BLEU_HEADER)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border    = _border_thin()
    ws.row_dimensions[ligne].height = 20


def _ecrire_donnees(ws, df, ligne_debut):
    for i, (_, row) in enumerate(df.iterrows()):
        fill = PatternFill("solid", fgColor=BLEU_CLAIR if i % 2 == 0 else BLANC)
        for j, val in enumerate(row, start=1):
            if hasattr(val, "item"):
                val = val.item()
            c = ws.cell(row=ligne_debut + i, column=j, value=val)
            c.font      = Font(name="Calibri", size=9)
            c.fill      = fill
            c.border    = _border_thin()
            c.alignment = Alignment(
                horizontal="center" if isinstance(val, (int, float)) else "left",
                vertical="center"
            )


def _ajuster_largeurs(ws, df):
    for j, col in enumerate(df.columns, start=1):
        max_len = max(
            len(str(col)),
            df[col].astype(str).str.len().max() if len(df) > 0 else 0
        )
        ws.column_dimensions[get_column_letter(j)].width = min(max_len + 4, 50)


def _creer_feuille_metre(wb, df, nom_feuille, titre, tabColor="2E75B6"):
    ws = wb.create_sheet(nom_feuille)
    ws.sheet_properties.tabColor = tabColor
    n_cols = max(len(df.columns), 1)
    _cellule_titre(ws, titre, 1, 1, n_cols)
    if df.empty:
        ws.cell(row=2, column=1, value="Aucune donnee disponible").font = Font(italic=True)
        return
    _ecrire_en_tetes(ws, list(df.columns), 2)
    _ecrire_donnees(ws, df, 3)
    if "Quantite" in df.columns:
        ligne_total = 3 + len(df)
        col_qte     = df.columns.tolist().index("Quantite") + 1
        ws.cell(row=ligne_total, column=col_qte - 1, value="TOTAL").font = Font(bold=True)
        c = ws.cell(row=ligne_total, column=col_qte, value=df["Quantite"].sum())
        c.font   = Font(bold=True, name="Calibri", size=10)
        c.fill   = PatternFill("solid", fgColor=GRIS_TOTAL)
        c.border = _border_thin()
        c.alignment = Alignment(horizontal="center")
    _ajuster_largeurs(ws, df)
    ws.freeze_panes = "A3"


def exporter_excel(df_metre_detail, df_global, df_par_planche, df_par_type, df_inventaire, projet="Réseau AEP"):
    """
    Genere un fichier Excel complet avec 5 feuilles :
      1. Resume / Statistiques
      2. Metre Global
      3. Metre par Planche
      4. Metre par Type d'ouvrage
      5. Inventaire source

    Retourne les bytes du fichier (compatible Streamlit download_button).
    """
    wb = Workbook()
    wb.remove(wb.active)
    date_str = datetime.now().strftime("%d/%m/%Y %H:%M")

    # Feuille Resume
    ws_r = wb.create_sheet("Resume")
    ws_r.sheet_properties.tabColor = "1A3A5C"
    _cellule_titre(ws_r, f"METRE DES PIECES SPECIALES — {projet.upper()}", 1, 1, 4, taille=14)
    ws_r.cell(row=2, column=1, value=f"Genere le : {date_str}").font = Font(italic=True, size=9, color="666666")
    infos = [
        ("Nombre de planches",        df_inventaire["Planche"].nunique()),
        ("Nombre total d'ouvrages",   int(df_inventaire["Nombre"].sum()) if "Nombre" in df_inventaire else 0),
        ("Types d'ouvrages distincts",df_inventaire["Type_ouvrage"].nunique()),
        ("Lignes de metre generees",  len(df_metre_detail)),
        ("References distinctes",     len(df_global)),
    ]
    for k, (label, val) in enumerate(infos, start=4):
        cl = ws_r.cell(row=k, column=1, value=label)
        cl.font = Font(bold=True, name="Calibri", size=10)
        cl.fill = PatternFill("solid", fgColor=BLEU_CLAIR)
        cl.border = _border_thin()
        cv = ws_r.cell(row=k, column=2, value=val)
        cv.font = Font(name="Calibri", size=10)
        cv.border = _border_thin()
        cv.alignment = Alignment(horizontal="center")
    ws_r.column_dimensions["A"].width = 35
    ws_r.column_dimensions["B"].width = 15

    # Autres feuilles
    _creer_feuille_metre(wb, df_global,     "Metre Global",     "METRE GLOBAL TOUTES PLANCHES",   tabColor="2E75B6")
    _creer_feuille_metre(wb, df_par_planche,"Par Planche",      "METRE PAR PLANCHE (LOT)",        tabColor="70AD47")
    _creer_feuille_metre(wb, df_par_type,   "Par Type Ouvrage", "METRE PAR TYPE D'OUVRAGE",       tabColor="ED7D31")

    # Inventaire source
    ws_inv = wb.create_sheet("Inventaire")
    ws_inv.sheet_properties.tabColor = "7F7F7F"
    _cellule_titre(ws_inv, "INVENTAIRE DES OUVRAGES HYDRAULIQUES", 1, 1, len(df_inventaire.columns))
    _ecrire_en_tetes(ws_inv, list(df_inventaire.columns), 2)
    _ecrire_donnees(ws_inv, df_inventaire, 3)
    _ajuster_largeurs(ws_inv, df_inventaire)

    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer.getvalue()
