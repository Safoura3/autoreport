"""AutoReport - generation automatique de rapports a partir d'un modele Word."""

from .data_loader import charger_donnees, colonnes_disponibles
from .report_generator import generer_rapports, creer_archive_zip
from .summary import construire_synthese

__version__ = "1.0.0"
__all__ = [
    "charger_donnees",
    "colonnes_disponibles",
    "generer_rapports",
    "creer_archive_zip",
    "construire_synthese",
]
