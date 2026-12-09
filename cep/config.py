"""Réglages de l'outil, conservés d'un lancement à l'autre (``config_check_ppts.json``).

    source          → « local » (dossier racine) ou « sharepoint » (lien SharePoint)
    racine          → dossier racine (source locale)
    lien_sharepoint → lien SharePoint du dossier racine (défaut : celui de bp_app)
    la_poste        → communes La Poste : arborescence ``<racine>/DepLAPOSTE/Dep<XX>/…``
    controle_seul   → contrôle des colonnes CDP / Auditeur seulement (aucun PPT lu)
    communes        → dernière sélection de communes
    ids_cibles      → ID saisis pour un audit restreint (vide : communes entières)
    type_ids        → nature de ces ID : « id_erreur » ou « id_imm »
    colonnes        → colonnes lues, valeur cible, ligne d'en-tête, dossier des PPT
    dossier_export  → dernier dossier d'export
    paralleles      → communes lues en même temps (threads, 1 à 16)
    paralleles_ppt  → PPT lus en même temps (threads, 1 à 32)

Un fichier absent ou illisible redonne les valeurs par défaut ; une clé
manquante est complétée par sa valeur par défaut.
"""

from __future__ import annotations

from dataclasses import dataclass, field
import json
import os
import threading
import time

from .chemins import CONFIG_FILE
from .constantes import SP_BASE
from .models.colonnes import ColonnesCible


@dataclass
class Parametres:
    source: str = "sharepoint"
    racine: str = ""
    lien_sharepoint: str = SP_BASE
    la_poste: bool = False
    controle_seul: bool = False
    communes: list[str] = field(default_factory=list)
    ids_cibles: list[str] = field(default_factory=list)
    type_ids: str = "id_erreur"
    colonnes: ColonnesCible = field(default_factory=ColonnesCible)
    dossier_export: str = ""
    paralleles: int = 4
    paralleles_ppt: int = 8

    def to_dict(self) -> dict:
        return {
            "source": self.source,
            "racine": self.racine,
            "lien_sharepoint": self.lien_sharepoint,
            "la_poste": self.la_poste,
            "controle_seul": self.controle_seul,
            "communes": list(self.communes),
            "ids_cibles": list(self.ids_cibles),
            "type_ids": self.type_ids,
            "colonnes": self.colonnes.to_dict(),
            "dossier_export": self.dossier_export,
            "paralleles": self.paralleles,
            "paralleles_ppt": self.paralleles_ppt,
        }

    @staticmethod
    def from_dict(data: dict | None) -> "Parametres":
        data = data if isinstance(data, dict) else {}
        defaut = Parametres()
        return Parametres(
            source="local" if data.get("source") == "local" else "sharepoint",
            racine=str(data.get("racine") or ""),
            lien_sharepoint=str(data.get("lien_sharepoint") or defaut.lien_sharepoint).strip(),
            la_poste=bool(data.get("la_poste", False)),
            controle_seul=bool(data.get("controle_seul", False)),
            communes=_liste(data.get("communes")),
            ids_cibles=_liste(data.get("ids_cibles")),
            type_ids="id_imm" if data.get("type_ids") == "id_imm" else "id_erreur",
            colonnes=ColonnesCible.from_dict(data.get("colonnes")),
            dossier_export=str(data.get("dossier_export") or ""),
            paralleles=_entier(data.get("paralleles"), defaut.paralleles, 1, 16),
            paralleles_ppt=_entier(data.get("paralleles_ppt"), defaut.paralleles_ppt, 1, 32),
        )


def charger(fichier: str = CONFIG_FILE) -> Parametres:
    """Réglages enregistrés, ou valeurs par défaut."""
    try:
        with open(fichier, encoding="utf-8") as f:
            return Parametres.from_dict(json.load(f))
    except (OSError, ValueError):
        return Parametres()


# Sous Windows, remplacer le fichier échoue tant qu'un autre programme le tient ouvert un
# instant (antivirus, OneDrive, indexation…) : on réessaie, puis on écrit directement.
ESSAIS_ENREGISTREMENT = 5
PAUSE_ENREGISTREMENT_S = 0.1


def enregistrer(parametres: Parametres, fichier: str = CONFIG_FILE) -> bool:
    """Enregistre (écriture atomique, réessayée). Retourne ``False`` en cas d'échec."""
    contenu = json.dumps(parametres.to_dict(), indent=2, ensure_ascii=False)
    tmp = f"{fichier}.{os.getpid()}.{threading.get_ident()}.tmp"
    try:
        for numero in range(ESSAIS_ENREGISTREMENT):
            try:
                with open(tmp, "w", encoding="utf-8") as f:
                    f.write(contenu)
                os.replace(tmp, fichier)
                return True
            except OSError:
                time.sleep(PAUSE_ENREGISTREMENT_S * (numero + 1))
        try:                                    # dernier recours : écriture directe
            with open(fichier, "w", encoding="utf-8") as f:
                f.write(contenu)
            return True
        except OSError:
            return False
    finally:
        try:
            os.remove(tmp)
        except OSError:
            pass


def _liste(valeur) -> list[str]:
    if not isinstance(valeur, list):
        return []
    return [str(v) for v in valeur if str(v).strip()]


def _entier(valeur, defaut: int, minimum: int, maximum: int) -> int:
    try:
        return max(minimum, min(maximum, int(valeur)))
    except (TypeError, ValueError):
        return defaut
