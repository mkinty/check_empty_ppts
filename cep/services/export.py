"""Export du rapport (Excel, CSV) et ouverture des fichiers.

Chaque écriture passe par un fichier temporaire remplacé d'un coup : un rapport
ouvert dans Excel n'est jamais vu à moitié écrit.
"""

from __future__ import annotations

import os
from pathlib import Path
import webbrowser

from ..models.audit import RapportAudit
from ..views.rapport_tableur import VIERGES, generer_csv, generer_xlsx

FORMATS = {
    "xlsx": ("Classeur Excel", "*.xlsx"),
    "csv": ("CSV (Excel, séparateur « ; »)", "*.csv"),
}


def nom_fichier_defaut(rapport: RapportAudit, extension: str = "xlsx") -> str:
    """Ex. ``ppts_vierges_20261201_1432.xlsx`` (``_laposte`` pour La Poste ; ``controle_ia_…``
    en contrôle CDP / Auditeur seul)."""
    poste = "_laposte" if rapport.la_poste else ""
    base = "controle_ia" if rapport.controle_seul else "ppts_vierges"
    return f"{base}{poste}_{rapport.date:%Y%m%d_%H%M}.{extension}"


def exporter(rapport: RapportAudit, chemin: str, format: str = "xlsx", categorie: str = VIERGES) -> str:
    if format == "csv":
        return exporter_csv(rapport, chemin, categorie)
    return exporter_xlsx(rapport, chemin)


def exporter_csv(rapport: RapportAudit, chemin: str, categorie: str = VIERGES) -> str:
    def ecrire(tmp: Path) -> None:
        with open(tmp, "w", encoding="utf-8-sig", newline="") as f:
            f.write(generer_csv(rapport, categorie))
    return _ecrire(chemin, ecrire)


def exporter_xlsx(rapport: RapportAudit, chemin: str) -> str:
    return _ecrire(chemin, lambda tmp: generer_xlsx(rapport).save(tmp))


def _ecrire(chemin: str, ecrire) -> str:
    cible = Path(chemin).expanduser().resolve()
    cible.parent.mkdir(parents=True, exist_ok=True)
    temporaire = cible.with_name(cible.name + ".tmp")
    try:
        ecrire(temporaire)
        os.replace(temporaire, cible)
    finally:
        if temporaire.exists():
            temporaire.unlink()
    return str(cible)


def ouvrir_fichier(chemin: str) -> bool:
    """Ouvre un fichier local (PPT, classeur…) ou une adresse web, avec l'application associée."""
    try:
        if chemin.startswith(("http://", "https://")):
            return webbrowser.open(chemin)
        if hasattr(os, "startfile"):
            os.startfile(chemin)  # type: ignore[attr-defined]
            return True
        return webbrowser.open(Path(chemin).resolve().as_uri())
    except OSError:
        return False
