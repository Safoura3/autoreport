"""
Tests unitaires pour AutoReport.

On verifie les deux briques essentielles :
1. le chargement des donnees,
2. la generation d'un rapport par ligne.

Lancement :  pytest
"""

from pathlib import Path

import pandas as pd
import pytest

from autoreport import charger_donnees, generer_rapports


# Dossier de ce fichier de test (pour retrouver les ressources du projet)
RACINE = Path(__file__).resolve().parent.parent
DONNEES = RACINE / "sample_data" / "donnees_exemple.csv"
MODELE = RACINE / "templates_word" / "modele_rapport.docx"


def test_charger_donnees_lit_le_csv():
    """Le chargement doit renvoyer un DataFrame non vide avec les bonnes colonnes."""
    df = charger_donnees(DONNEES)
    assert isinstance(df, pd.DataFrame)
    assert len(df) == 6
    assert "reference" in df.columns


def test_charger_donnees_fichier_absent():
    """Un fichier inexistant doit lever une erreur claire."""
    with pytest.raises(FileNotFoundError):
        charger_donnees("fichier_qui_nexiste_pas.csv")


def test_generer_rapports_cree_un_fichier_par_ligne(tmp_path):
    """Pour N lignes de donnees, on doit obtenir N rapports Word."""
    df = charger_donnees(DONNEES)
    fichiers = generer_rapports(df, MODELE, tmp_path, champ_nom="reference")
    assert len(fichiers) == len(df)
    for chemin in fichiers:
        assert chemin.exists()
        assert chemin.suffix == ".docx"
