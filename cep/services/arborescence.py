"""Où se trouvent les fichiers d'une commune, et comment ouvrir un PPT.

Arborescence (identique à bp_app) :

    <racine>/Dep<XX>/<commune>/audit_*.xlsx
    <racine>/Dep<XX>/<commune>/analyse/cas_analyse_<ID erreur>.pptx

Avec l'option **La Poste**, tout est un niveau plus bas, sous ``DepLAPOSTE`` :

    <racine>/DepLAPOSTE/Dep<XX>/<commune>/…

Lien d'ouverture d'un PPT sur SharePoint : celui de ``bpa.services.communes.build_link``,

    https://<hôte>/:p:/r<chemin du fichier>?web=1

qui ouvre le PPT dans PowerPoint Online (ou l'application, selon le poste).
Avec le dossier racine par défaut, c'est exactement
``f"{SP_BASE}/{dep}/{commune}/analyse/{fichier}?web=1"``.
"""

from __future__ import annotations

import os
from urllib.parse import quote, unquote, urlsplit

from ..constantes import DEP_LAPOSTE, dossier_departement


# ── Dossier local / WebDAV ────────────────────────────────────────
def racine_effective(racine: str, la_poste: bool = False) -> str:
    """Dossier sous lequel se trouvent les ``Dep<XX>`` (``<racine>/DepLAPOSTE`` pour La Poste)."""
    return os.path.join(racine, DEP_LAPOSTE) if la_poste else racine


def dossier_commune(racine: str, commune: str, la_poste: bool = False) -> str:
    code = str(commune).strip().upper()
    return os.path.join(racine_effective(racine, la_poste), dossier_departement(code), code)


# ── Chemins serveur SharePoint (``/sites/X/Docs/…``) ─────────────
def racine_serveur(chemin_racine: str, la_poste: bool = False) -> str:
    chemin = chemin_racine.rstrip("/")
    return f"{chemin}/{DEP_LAPOSTE}" if la_poste else chemin


def dossier_commune_serveur(chemin_racine: str, commune: str, la_poste: bool = False) -> str:
    code = str(commune).strip().upper()
    return f"{racine_serveur(chemin_racine, la_poste)}/{dossier_departement(code)}/{code}"


def lien_ouverture(hote: str, chemin_fichier: str) -> str:
    """Lien « :p:/r » d'un PPT sur SharePoint (format de bp_app)."""
    return f"https://{hote}/:p:/r{quote(chemin_fichier, safe='/')}?web=1"


def lien_depuis_url(url_fichier: str) -> str:
    """Adresse https d'un PPT → lien d'ouverture « :p:/r … ?web=1 »."""
    morceaux = urlsplit(url_fichier)
    return lien_ouverture(morceaux.hostname or "", unquote(morceaux.path))
