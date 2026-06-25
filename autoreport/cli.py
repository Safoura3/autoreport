"""
Interface en ligne de commande (CLI) pour AutoReport.

Exemple d'utilisation :

    python -m autoreport.cli \
        --donnees sample_data/donnees_exemple.csv \
        --modele templates_word/modele_rapport.docx \
        --sortie rapports_generes \
        --champ-nom reference \
        --statut statut

Cette commande lit les donnees, genere un rapport Word par ligne,
cree une synthese Excel et regroupe le tout dans une archive .zip.
"""

import argparse
from pathlib import Path

from .data_loader import charger_donnees
from .report_generator import generer_rapports, creer_archive_zip
from .summary import construire_synthese


def construire_parseur() -> argparse.ArgumentParser:
    """Definit les arguments acceptes par la commande."""
    parseur = argparse.ArgumentParser(
        prog="autoreport",
        description="Genere automatiquement des rapports Word a partir d'un modele.",
    )
    parseur.add_argument("--donnees", required=True, help="Fichier de donnees (.csv ou .xlsx)")
    parseur.add_argument("--modele", required=True, help="Modele Word (.docx) avec balises Jinja2")
    parseur.add_argument("--sortie", default="rapports_generes", help="Dossier de sortie")
    parseur.add_argument("--champ-nom", default=None, help="Colonne utilisee pour nommer les fichiers")
    parseur.add_argument("--statut", default=None, help="Colonne utilisee pour la synthese par statut")
    parseur.add_argument("--zip", action="store_true", help="Regrouper les rapports dans une archive .zip")
    return parseur


def main(argv: list[str] | None = None) -> int:
    """Point d'entree de la CLI. Renvoie 0 si tout s'est bien passe."""
    args = construire_parseur().parse_args(argv)

    print(f"[1/4] Lecture des donnees : {args.donnees}")
    df = charger_donnees(args.donnees)
    print(f"      -> {len(df)} ligne(s), {len(df.columns)} colonne(s)")

    print(f"[2/4] Generation des rapports a partir de : {args.modele}")
    fichiers = generer_rapports(
        df,
        chemin_modele=args.modele,
        dossier_sortie=args.sortie,
        champ_nom=args.champ_nom,
    )
    print(f"      -> {len(fichiers)} rapport(s) cree(s) dans '{args.sortie}'")

    print("[3/4] Construction de la synthese Excel")
    chemin_synthese = Path(args.sortie) / "synthese.xlsx"
    construire_synthese(df, chemin_synthese, champ_statut=args.statut)
    print(f"      -> {chemin_synthese}")

    if args.zip:
        print("[4/4] Creation de l'archive .zip")
        chemin_zip = Path(args.sortie) / "rapports.zip"
        creer_archive_zip(fichiers, chemin_zip)
        print(f"      -> {chemin_zip}")
    else:
        print("[4/4] Archive .zip non demandee (option --zip pour l'activer)")

    print("\nTermine avec succes.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
