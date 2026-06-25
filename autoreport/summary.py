"""
Construction d'une synthese Excel (mini tableau de bord).

A partir des donnees source, on produit un fichier Excel qui recapitule
le nombre de rapports generes et, si une colonne de statut est fournie,
la repartition par statut. Pratique pour piloter une campagne de rapports.
"""

from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment


def construire_synthese(
    df: pd.DataFrame,
    chemin_sortie: str | Path,
    champ_statut: str | None = None,
) -> Path:
    """Genere un fichier Excel de synthese.

    Args:
        df: les donnees source.
        chemin_sortie: chemin du fichier .xlsx a creer.
        champ_statut: colonne servant a calculer une repartition (optionnel).

    Returns:
        Le chemin du fichier Excel cree.
    """
    chemin_sortie = Path(chemin_sortie)

    classeur = Workbook()
    feuille = classeur.active
    feuille.title = "Synthese"

    # Styles reutilisables
    titre_font = Font(bold=True, size=14, color="0E3A52")
    entete_font = Font(bold=True, color="FFFFFF")
    entete_fill = PatternFill("solid", fgColor="1B7FA8")
    centre = Alignment(horizontal="center")

    # --- Titre ---
    feuille["A1"] = "Synthese de la campagne de rapports"
    feuille["A1"].font = titre_font

    # --- Indicateurs principaux (KPI) ---
    feuille["A3"] = "Nombre total de rapports"
    feuille["B3"] = len(df)
    feuille["A4"] = "Nombre de colonnes de donnees"
    feuille["B4"] = len(df.columns)
    for cellule in ("A3", "A4"):
        feuille[cellule].font = Font(bold=True)

    # --- Repartition par statut (si demandee) ---
    if champ_statut and champ_statut in df.columns:
        feuille["A6"] = f"Repartition par '{champ_statut}'"
        feuille["A6"].font = Font(bold=True, size=12)

        feuille["A7"] = champ_statut
        feuille["B7"] = "Nombre"
        for cellule in ("A7", "B7"):
            feuille[cellule].font = entete_font
            feuille[cellule].fill = entete_fill
            feuille[cellule].alignment = centre

        comptage = df[champ_statut].value_counts()
        ligne = 8
        for valeur, nombre in comptage.items():
            feuille[f"A{ligne}"] = str(valeur)
            feuille[f"B{ligne}"] = int(nombre)
            ligne += 1

    # Largeur des colonnes pour la lisibilite
    feuille.column_dimensions["A"].width = 32
    feuille.column_dimensions["B"].width = 14

    classeur.save(chemin_sortie)
    return chemin_sortie
