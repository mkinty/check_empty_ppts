"""Constantes du domaine : arborescence SharePoint, nommage des fichiers, règle de ciblage.

Même arborescence que bp_app (``bpa.constantes`` / ``bpa.services.communes.build_link``) :

    {SP_BASE}/{Dep<XX>}/{commune}/analyse/cas_analyse_<ID erreur>.pptx
    {SP_BASE}/DepLAPOSTE/{Dep<XX>}/{commune}/analyse/cas_analyse_<ID erreur>.pptx   (La Poste)
"""

# Dossier racine par défaut : celui de bp_app (lien « :p:/r » d'ouverture d'un PPT).
SP_BASE = (
    "https://globaltelko.sharepoint.com/:p:/r/sites/SwapAdresse/"
    "Documents%20partages/Etude%20Cible/audit_SNA"
)

PREFIXE_DEP = "Dep"
DEP_LAPOSTE = "DepLAPOSTE"      # arborescence dédiée aux communes La Poste
PPT_FOLDER = "analyse"          # sous-dossier des PPT dans le dossier d'une commune

PREFIXE_AUDIT = "audit_"
EXTENSION_AUDIT = ".xlsx"
NOM_ONGLET_AUDIT = "Audit"

PREFIXE_PPT = "cas_analyse_"
EXTENSION_PPT = ".pptx"

# Valeur attendue dans « CDP » ET « Auditeur » pour qu'un PPT soit audité (casse comprise).
VALEUR_CIBLE = "IA BABAYAGA"


def nom_ppt(id_erreur: str) -> str:
    """``04001_171`` → ``cas_analyse_04001_171.pptx`` (nommage de bp_app)."""
    return f"{PREFIXE_PPT}{str(id_erreur).strip()}{EXTENSION_PPT}"


def dossier_departement(commune: str) -> str:
    """``13001`` → ``Dep13`` ; ``2A004`` → ``Dep2A``."""
    return f"{PREFIXE_DEP}{str(commune).strip().upper()[:2]}"


def est_dossier_departement(nom: str) -> bool:
    """``Dep13``, ``dep2A``, ``Dep97`` — mais pas ``DepLAPOSTE`` (deux caractères après « Dep »)."""
    return (nom[:len(PREFIXE_DEP)].casefold() == PREFIXE_DEP.casefold()
            and len(nom) == len(PREFIXE_DEP) + 2 and nom[len(PREFIXE_DEP):].isalnum())
