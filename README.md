# AutoReport — Générateur automatique de rapports

**AutoReport** transforme un fichier de données (CSV ou Excel) et un modèle Word
en une série de rapports générés automatiquement : **une ligne de données = un rapport**.
L'outil produit aussi une **synthèse Excel** (mini tableau de bord) et regroupe le tout
dans une archive `.zip`.

Il s'utilise en **ligne de commande** ou via une **interface web** simple.

> Cas d'usage typique : automatiser la rédaction de comptes rendus, de fiches ou de
> livrables répétitifs (rapports d'essais, attestations, fiches client…) à partir d'un
> modèle existant, pour gagner un temps considérable et fiabiliser la mise en forme.

---

## Fonctionnalités

- Lecture de données depuis **CSV** ou **Excel** (`.xlsx`, `.xls`)
- Génération d'un **document Word** par ligne, à partir d'un **modèle** avec balises `{{ ... }}`
- Nommage automatique des fichiers à partir d'une colonne (ex. `reference`)
- **Synthèse Excel** : nombre de rapports + répartition par statut
- Regroupement des rapports dans une **archive `.zip`**
- **Interface web** (Flask) : on téléverse ses fichiers, on télécharge le résultat
- **Tests unitaires** (pytest)

## Technologies

Python · pandas · python-docx / docxtpl · openpyxl · Flask · pytest

---

## Installation

```bash
git clone https://github.com/Safoura3/autoreport.git
cd autoreport
pip install -r requirements.txt
```

## Utilisation — ligne de commande

```bash
python -m autoreport.cli \
    --donnees sample_data/donnees_exemple.csv \
    --modele templates_word/modele_rapport.docx \
    --sortie rapports_generes \
    --champ-nom reference \
    --statut statut \
    --zip
```

Résultat : un dossier `rapports_generes/` contenant un fichier Word par ligne,
une `synthese.xlsx` et une `rapports.zip`.

## Utilisation — interface web

```bash
python app.py
```

Puis ouvrir **http://127.0.0.1:5000** : téléverser le fichier de données (et
éventuellement son propre modèle), puis télécharger l'archive générée.

---

## Comment fonctionne le modèle Word ?

Le modèle est un fichier `.docx` classique dans lequel on insère des **balises** entre
double accolades, correspondant aux **noms des colonnes** des données :

```
Référence : {{ reference }}
Pièce testée : {{ piece }}
Statut : {{ statut }}
```

Pour chaque ligne, AutoReport remplace ces balises par les valeurs de la ligne.

## Structure du projet

```
autoreport/
├── autoreport/              # cœur du projet (package Python)
│   ├── data_loader.py       # lecture & validation des données
│   ├── report_generator.py  # génération des rapports Word + archive zip
│   ├── summary.py           # synthèse Excel (KPI)
│   └── cli.py               # interface en ligne de commande
├── app.py                   # interface web (Flask)
├── templates/index.html     # page web
├── templates_word/          # modèle Word d'exemple
├── sample_data/             # jeu de données d'exemple
├── tests/                   # tests unitaires (pytest)
├── requirements.txt
└── README.md
```

## Tests

```bash
pytest
```

---

## Auteure

Projet réalisé par **Safoura Mamboune Ndam** — étudiante en ingénierie informatique
(spécialité Transformation Digitale & Innovation).
