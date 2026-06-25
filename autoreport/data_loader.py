"""
Chargement et validation des donnees source.

Ce module lit un fichier de donnees (CSV ou Excel) et le transforme en
DataFrame pandas propre, pret a alimenter la generation des rapports.
"""

from pathlib import Path
import pandas as pd


# Extensions de fichiers acceptees en entree
EXTENSIONS_SUPPORTEES = {".csv", ".xlsx", ".xls"}


def charger_donnees(chemin_fichier: str | Path) -> pd.DataFrame:
    """Charge un fichier de donnees et renvoie un DataFrame nettoye.

    Args:
        chemin_fichier: chemin vers un fichier .csv, .xlsx ou .xls.

    Returns:
        Un DataFrame pandas dont les colonnes sont normalisees
        (espaces supprimes, pas de lignes entierement vides).

    Raises:
        FileNotFoundError: si le fichier n'existe pas.
        ValueError: si l'extension n'est pas prise en charge ou si le
            fichier est vide.
    """
    chemin = Path(chemin_fichier)

    if not chemin.exists():
        raise FileNotFoundError(f"Fichier introuvable : {chemin}")

    extension = chemin.suffix.lower()
    if extension not in EXTENSIONS_SUPPORTEES:
        raise ValueError(
            f"Extension non supportee : {extension}. "
            f"Formats acceptes : {', '.join(sorted(EXTENSIONS_SUPPORTEES))}"
        )

    # Lecture selon le format
    if extension == ".csv":
        df = pd.read_csv(chemin)
    else:
        df = pd.read_excel(chemin)

    # Nettoyage de base : on enleve les lignes totalement vides
    df = df.dropna(how="all")

    # On normalise les noms de colonnes (espaces en trop)
    df.columns = [str(col).strip() for col in df.columns]

    if df.empty:
        raise ValueError("Le fichier de donnees ne contient aucune ligne.")

    return df


def colonnes_disponibles(df: pd.DataFrame) -> list[str]:
    """Renvoie la liste des colonnes du DataFrame (utile pour l'interface)."""
    return list(df.columns)
