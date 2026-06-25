"""
Generation des rapports Word a partir d'un modele (template).

Le principe : on dispose d'un modele Word (.docx) contenant des balises
Jinja2 (ex. {{ reference }}). Pour chaque ligne du fichier de donnees,
on remplit le modele avec les valeurs de la ligne et on enregistre un
document genere. On peut ensuite regrouper tous les rapports dans une
archive .zip.
"""

from pathlib import Path
import re
import zipfile

import pandas as pd
from docxtpl import DocxTemplate


def _nettoyer_nom_fichier(valeur: str) -> str:
    """Transforme une valeur en nom de fichier sur (sans caracteres interdits)."""
    valeur = str(valeur).strip()
    # On remplace tout caractere problematique par un tiret bas
    valeur = re.sub(r"[^\w\-. ]", "_", valeur)
    valeur = valeur.replace(" ", "_")
    return valeur or "rapport"


def generer_rapports(
    df: pd.DataFrame,
    chemin_modele: str | Path,
    dossier_sortie: str | Path,
    champ_nom: str | None = None,
) -> list[Path]:
    """Genere un rapport Word par ligne du DataFrame.

    Args:
        df: les donnees (un rapport sera produit par ligne).
        chemin_modele: le modele Word (.docx) contenant les balises Jinja2.
        dossier_sortie: dossier ou seront ecrits les rapports generes.
        champ_nom: nom de la colonne utilisee pour nommer chaque fichier.
            Si None, on utilise un compteur (rapport_1.docx, ...).

    Returns:
        La liste des chemins des fichiers generes.
    """
    chemin_modele = Path(chemin_modele)
    dossier_sortie = Path(dossier_sortie)
    dossier_sortie.mkdir(parents=True, exist_ok=True)

    if champ_nom is not None and champ_nom not in df.columns:
        raise ValueError(
            f"La colonne '{champ_nom}' n'existe pas dans les donnees."
        )

    fichiers_generes: list[Path] = []

    for index, ligne in df.iterrows():
        # Le contexte est un dictionnaire {nom_colonne: valeur} pour cette ligne
        contexte = {cle: ("" if pd.isna(val) else val) for cle, val in ligne.items()}

        # On (re)charge le modele a chaque iteration pour repartir d'une base saine
        document = DocxTemplate(chemin_modele)
        document.render(contexte)

        # Construction du nom de fichier
        if champ_nom:
            base = _nettoyer_nom_fichier(ligne[champ_nom])
        else:
            base = f"rapport_{index + 1}"

        chemin_sortie = dossier_sortie / f"{base}.docx"

        # Evite d'ecraser un fichier au meme nom (doublons)
        compteur = 2
        while chemin_sortie.exists():
            chemin_sortie = dossier_sortie / f"{base}_{compteur}.docx"
            compteur += 1

        document.save(chemin_sortie)
        fichiers_generes.append(chemin_sortie)

    return fichiers_generes


def creer_archive_zip(fichiers: list[Path], chemin_zip: str | Path) -> Path:
    """Regroupe une liste de fichiers dans une archive .zip."""
    chemin_zip = Path(chemin_zip)
    with zipfile.ZipFile(chemin_zip, "w", zipfile.ZIP_DEFLATED) as archive:
        for fichier in fichiers:
            archive.write(fichier, arcname=Path(fichier).name)
    return chemin_zip
