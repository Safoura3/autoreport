"""
Interface web (Flask) pour AutoReport.

L'utilisateur televerse un fichier de donnees (CSV/Excel) et, optionnellement,
son propre modele Word. L'application genere un rapport par ligne, construit une
synthese Excel, regroupe le tout dans une archive .zip et la propose au
telechargement.

Lancement :
    python app.py
Puis ouvrir http://127.0.0.1:5000 dans le navigateur.
"""

import tempfile
from pathlib import Path

from flask import Flask, request, render_template, send_file, flash, redirect, url_for

from autoreport import (
    charger_donnees,
    generer_rapports,
    creer_archive_zip,
    construire_synthese,
)

app = Flask(__name__)
app.secret_key = "autoreport-demo"  # necessaire pour les messages flash

# Modele utilise par defaut si l'utilisateur n'en fournit pas
MODELE_PAR_DEFAUT = Path(__file__).parent / "templates_word" / "modele_rapport.docx"


@app.route("/")
def accueil():
    """Affiche le formulaire d'upload."""
    return render_template("index.html")


@app.route("/generer", methods=["POST"])
def generer():
    """Recoit les fichiers, genere les rapports et renvoie l'archive .zip."""
    fichier_donnees = request.files.get("donnees")
    if not fichier_donnees or fichier_donnees.filename == "":
        flash("Merci de fournir un fichier de donnees (CSV ou Excel).")
        return redirect(url_for("accueil"))

    champ_nom = request.form.get("champ_nom") or None
    champ_statut = request.form.get("champ_statut") or None

    # On travaille dans un dossier temporaire isole
    dossier_temp = Path(tempfile.mkdtemp(prefix="autoreport_"))
    chemin_donnees = dossier_temp / fichier_donnees.filename
    fichier_donnees.save(chemin_donnees)

    # Modele : celui televerse, sinon le modele par defaut
    fichier_modele = request.files.get("modele")
    if fichier_modele and fichier_modele.filename != "":
        chemin_modele = dossier_temp / fichier_modele.filename
        fichier_modele.save(chemin_modele)
    else:
        chemin_modele = MODELE_PAR_DEFAUT

    try:
        df = charger_donnees(chemin_donnees)
        dossier_sortie = dossier_temp / "rapports"
        fichiers = generer_rapports(
            df, chemin_modele, dossier_sortie, champ_nom=champ_nom
        )
        construire_synthese(df, dossier_sortie / "synthese.xlsx", champ_statut=champ_statut)
        chemin_zip = dossier_temp / "rapports.zip"
        tous_les_fichiers = fichiers + [dossier_sortie / "synthese.xlsx"]
        creer_archive_zip(tous_les_fichiers, chemin_zip)
    except (ValueError, FileNotFoundError) as erreur:
        flash(f"Erreur : {erreur}")
        return redirect(url_for("accueil"))

    return send_file(chemin_zip, as_attachment=True, download_name="rapports.zip")


if __name__ == "__main__":
    app.run(debug=True)
