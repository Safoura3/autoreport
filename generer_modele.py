"""Cree un modele Word d'exemple avec des balises Jinja2 (a lancer une seule fois)."""
from pathlib import Path
from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

doc = Document()

titre = doc.add_heading("RAPPORT D'ESSAI", level=0)
titre.alignment = WD_ALIGN_PARAGRAPH.CENTER

p = doc.add_paragraph()
run = p.add_run("Reference : {{ reference }}")
run.bold = True
run.font.size = Pt(13)

doc.add_paragraph("Piece testee : {{ piece }}")
doc.add_paragraph("Type d'essai : {{ type_essai }}")
doc.add_paragraph("Date de l'essai : {{ date_essai }}")
doc.add_paragraph("Operateur : {{ operateur }}")

doc.add_heading("Resultats", level=1)
doc.add_paragraph("Valeur mesuree : {{ valeur_mesuree }} {{ unite }}")
doc.add_paragraph("Seuil de reference : {{ seuil }} {{ unite }}")

p_statut = doc.add_paragraph()
p_statut.add_run("Statut : ").bold = True
p_statut.add_run("{{ statut }}").bold = True

doc.add_paragraph()
doc.add_paragraph("Document genere automatiquement par AutoReport.")

Path("templates_word").mkdir(exist_ok=True)
doc.save("templates_word/modele_rapport.docx")
print("Modele cree : templates_word/modele_rapport.docx")
