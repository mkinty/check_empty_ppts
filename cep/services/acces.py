"""Accès aux fichiers d'une commune, quelle que soit la source.

Une même interface pour le dossier local (ou WebDAV) et pour l'API SharePoint :

    lister_communes()          toutes les communes <racine>[/DepLAPOSTE]/Dep<XX>/<commune>
    existe(commune)            le dossier de la commune existe-t-il ?
    trouver_audit(commune)     fichier audit_*.xlsx (chemin ou adresse), ou None
    conflits(commune)          copies de conflit (deuxième audit_*.xlsx)
    lisible(chemin)            chemin local lisible du fichier audit (téléchargé si besoin)
    ppts(commune)              PPT de la commune : {nom en minuscules: référence}, et dossier
    ouvrir_ppt(référence)      ce que lit ``analyse_ppt.analyser_ppt`` (chemin ou fichier par plages)
    lien_ppt(référence)        ce qu'on ouvre au clic (fichier local, ou lien « :p:/r … ?web=1 »)

Les PPT sont cherchés dans ``<commune>/analyse/`` (réglable), puis, à défaut,
directement dans le dossier de la commune. Un ``.pptx`` l'emporte sur un ``.ppt``
de même nom ; les fichiers verrou ``~$…`` d'Office sont ignorés.
"""

from __future__ import annotations

from dataclasses import dataclass
import os
import shutil
import tempfile
import threading
import time

from ..constantes import EXTENSION_AUDIT, EXTENSION_PPT, PREFIXE_AUDIT, est_dossier_departement
from ..models.source import API, WEBDAV, SourceAudit
from . import sharepoint_rest as rest
from .arborescence import (
    dossier_commune, dossier_commune_serveur, lien_depuis_url, lien_ouverture, racine_effective,
    racine_serveur,
)


@dataclass(frozen=True)
class CommuneDetectee:
    code: str
    departement: str
    dossier: str
    a_fichier: bool = True


@dataclass
class ListePpt:
    dossier: str                      # où ils ont été trouvés (affichage)
    fichiers: dict[str, str]          # nom en minuscules → référence (chemin, ou chemin serveur)


def _est_ppt(nom: str) -> bool:
    bas = nom.lower()
    return not nom.startswith("~$") and (bas.endswith(EXTENSION_PPT) or bas.endswith(".ppt"))


def _indexer(noms_refs: list[tuple[str, str]]) -> dict[str, str]:
    """``{nom.pptx en minuscules: réf}`` ; un ``.ppt`` est indexé sous son nom ``.pptx`` s'il est seul."""
    index: dict[str, str] = {}
    for nom, ref in sorted(noms_refs, key=lambda x: x[0].lower().endswith(".ppt")):   # .pptx d'abord
        cle = nom.lower()
        if cle.endswith(".ppt"):
            cle += "x"
        index.setdefault(cle, ref)
    return index


class AccesFichiers:
    """Dossier local, ou chemin WebDAV (``\\\\hôte@SSL\\DavWWWRoot\\…``)."""

    def __init__(self, source: SourceAudit, la_poste: bool = False, dossier_ppt: str = "analyse"):
        self.source = source
        self.la_poste = la_poste
        self.dossier_ppt = dossier_ppt
        self.racine = racine_effective(source.racine, la_poste)

    def __enter__(self) -> "AccesFichiers":
        return self

    def __exit__(self, *exc) -> bool:
        return False

    # ── Communes ──────────────────────────────────────────────────
    def dossier(self, commune: str) -> str:
        return dossier_commune(self.source.racine, commune, self.la_poste)

    def existe(self, commune: str) -> bool:
        return os.path.isdir(self.dossier(commune))

    def lister_communes(self) -> list[CommuneDetectee]:
        communes: dict[str, CommuneDetectee] = {}
        for dep in _lister(self.racine):
            chemin_dep = os.path.join(self.racine, dep)
            if not est_dossier_departement(dep) or not os.path.isdir(chemin_dep):
                continue
            for nom in _lister(chemin_dep):
                chemin = os.path.join(chemin_dep, nom)
                code = "".join(nom.split()).upper()
                if os.path.isdir(chemin) and code not in communes:
                    communes[code] = CommuneDetectee(code, code[:2], chemin, self._premier_audit(chemin) is not None)
        return sorted(communes.values(), key=lambda c: c.code)

    # ── Fichier audit ─────────────────────────────────────────────
    def trouver_audit(self, commune: str) -> str | None:
        return self._premier_audit(self.dossier(commune))

    def conflits(self, commune: str) -> list[str]:
        audits = self._audits(self.dossier(commune))
        return audits[1:]

    def lisible(self, chemin: str) -> str:
        return chemin

    def adresse(self, chemin: str) -> str:
        if self.source.mode == WEBDAV:
            from .sharepoint import url_depuis_webdav
            return url_depuis_webdav(chemin) or chemin
        return chemin

    @staticmethod
    def _audits(dossier: str) -> list[str]:
        return [os.path.join(dossier, n) for n in _lister(dossier)
                if n.startswith(PREFIXE_AUDIT) and n.endswith(EXTENSION_AUDIT) and not n.startswith("~$")]

    def _premier_audit(self, dossier: str) -> str | None:
        audits = self._audits(dossier)
        return audits[0] if audits else None

    # ── PPT ───────────────────────────────────────────────────────
    def ppts(self, commune: str) -> ListePpt:
        dossier = self.dossier(commune)
        sous_dossier = os.path.join(dossier, self.dossier_ppt) if self.dossier_ppt else dossier
        trouves = [(n, os.path.join(sous_dossier, n)) for n in _lister(sous_dossier) if _est_ppt(n)]
        if not trouves and sous_dossier != dossier:
            trouves = [(n, os.path.join(dossier, n)) for n in _lister(dossier) if _est_ppt(n)]
            if trouves:
                return ListePpt(dossier, _indexer(trouves))
        return ListePpt(sous_dossier, _indexer(trouves))

    def ouvrir_ppt(self, reference: str):
        return reference

    def sonder(self) -> bool:
        """La source répond-elle ? (reprise après une coupure réseau)"""
        return os.path.isdir(self.racine)

    def session_valide(self) -> bool:
        """Après un refus d'accès : la session est-elle toujours ouverte ? (sans objet en local)"""
        return True

    def lien_ppt(self, reference: str) -> str:
        if self.source.mode == WEBDAV:
            adresse = self.adresse(reference)
            if adresse != reference:
                return lien_depuis_url(adresse)
        return reference


class AccesApi(AccesFichiers):
    """Source ``api`` : dossiers listés et fichiers lus par l'API SharePoint, avec la session du
    navigateur. Les fichiers audit sont téléchargés dans un dossier temporaire supprimé à la fin ;
    les PPT ne sont lus que par plages (quelques Ko chacun)."""

    def __init__(self, source: SourceAudit, la_poste: bool = False, dossier_ppt: str = "analyse",
                 client: rest.ClientSharePoint | None = None):
        super().__init__(source, la_poste, dossier_ppt)
        if client is None:
            from .sharepoint import client_pour
            client = client_pour(source.lien)
        self.client = client
        self.racine_srv = rest.chemin_serveur(source.lien)
        self.racine = racine_serveur(self.racine_srv, la_poste)
        self._temp = ""
        self._compteur = 0
        self._verrou = threading.Lock()
        self._verrou_arbo = threading.Lock()
        self._arbo_audit: dict[str, list[dict]] | None = None
        self.interdit = ""

    def __enter__(self) -> "AccesApi":
        self._temp = tempfile.mkdtemp(prefix="cep_sharepoint_")
        return self

    def __exit__(self, *exc) -> bool:
        shutil.rmtree(self._temp, ignore_errors=True)
        return False

    def dossier(self, commune: str) -> str:
        return dossier_commune_serveur(self.racine_srv, commune, self.la_poste)

    def _arbo(self) -> dict[str, list[dict]]:
        # Lue une seule fois pour tout l'audit (un seul thread la charge) : la relire toutes
        # les 10 min, c'était ~100 requêtes par rechargement, en plein audit, par plusieurs threads.
        if self._arbo_audit is None:
            with self._verrou_arbo:
                if self._arbo_audit is None:
                    self._arbo_audit = self.client.arborescence(self.racine)
        return self._arbo_audit

    def existe(self, commune: str) -> bool:
        return commune.strip().upper() in self._arbo()

    def lister_communes(self) -> list[CommuneDetectee]:
        return [CommuneDetectee(code, dep, self.client.url(self.dossier(code)), a)
                for code, dep, a in rest.lister_communes(self.client, self.racine, forcer=True)]

    def _fichiers_commune(self, commune: str) -> list[dict]:
        code = commune.strip().upper()
        arbo = self._arbo()
        if code in arbo:
            return arbo[code]
        try:
            return self.client.fichiers(self.dossier(code))
        except FileNotFoundError:
            return []

    def trouver_audit(self, commune: str) -> str | None:
        nom = rest.fichier_audit(self._fichiers_commune(commune))
        return self.client.url(f"{self.dossier(commune)}/{nom}") if nom else None

    def conflits(self, commune: str) -> list[str]:
        return [f"{nom} ({date})" for nom, date in rest.copies_de_conflit(self._fichiers_commune(commune))]

    def lisible(self, chemin: str) -> str:
        if not self._temp:
            raise RuntimeError("AccesApi s'utilise dans un bloc « with »")
        if self.interdit:
            raise rest.TelechargementInterdit(self.interdit)
        with self._verrou:
            self._compteur += 1
            destination = os.path.join(self._temp, f"{self._compteur:05d}_{chemin.rsplit('/', 1)[-1].replace('%20', ' ')}")
        try:
            return self.client.telecharger(rest.chemin_serveur(chemin), destination)
        except rest.TelechargementInterdit as exc:
            self.interdit = str(exc)
            raise

    def adresse(self, chemin: str) -> str:
        return chemin

    def ppts(self, commune: str) -> ListePpt:
        dossier = self.dossier(commune)
        sous_dossier = f"{dossier}/{self.dossier_ppt}" if self.dossier_ppt else dossier
        try:
            fichiers = self.client.fichiers(sous_dossier) if self.dossier_ppt else self._fichiers_commune(commune)
        except FileNotFoundError:
            fichiers = []
        trouves = [(f["Name"], f"{sous_dossier}/{f['Name']}") for f in fichiers if _est_ppt(f["Name"])]
        if not trouves and self.dossier_ppt:
            trouves = [(f["Name"], f"{dossier}/{f['Name']}") for f in self._fichiers_commune(commune)
                       if _est_ppt(f["Name"])]
            if trouves:
                return ListePpt(self.client.url(dossier), _indexer(trouves))
        return ListePpt(self.client.url(sous_dossier), _indexer(trouves))

    def ouvrir_ppt(self, reference: str):
        if self.interdit:
            raise rest.TelechargementInterdit(self.interdit)
        if reference.lower().endswith(".ppt"):
            return reference                    # signalé « format .ppt » sans rien télécharger
        try:
            return self.client.ouvrir_par_plages(reference)
        except rest.TelechargementInterdit as exc:
            self.interdit = str(exc)
            raise

    def lien_ppt(self, reference: str) -> str:
        return lien_ouverture(self.client.hote, reference)

    def sonder(self) -> bool:
        return self.client.sonder(self.racine_srv)

    # Après un refus d'accès, la session est revérifiée sur le dossier racine (avec quelques
    # secondes d'écart : SharePoint renouvelle parfois la session par une redirection).
    ESSAIS_SESSION = 3
    PAUSE_SESSION_S = 10.0

    def session_valide(self) -> bool:
        for numero in range(self.ESSAIS_SESSION):
            try:
                self.client.verifier(self.racine_srv, essais=1)
                return True
            except rest.SessionPerdue:
                return False                    # navigateur fermé : inutile d'insister
            except rest.AuthentificationRequise:
                pass
            except Exception:  # noqa: BLE001 — réseau, dossier… : la session n'est pas en cause
                return True
            if numero + 1 < self.ESSAIS_SESSION:
                time.sleep(self.PAUSE_SESSION_S)
        return False


def acces_pour(source: SourceAudit, la_poste: bool = False, dossier_ppt: str = "analyse") -> AccesFichiers:
    """Accès aux fichiers adapté à la source (contexte à ouvrir avec ``with``)."""
    if source.mode == API:
        return AccesApi(source, la_poste, dossier_ppt)
    return AccesFichiers(source, la_poste, dossier_ppt)


def _lister(chemin: str) -> list[str]:
    try:
        return sorted(os.listdir(chemin))
    except OSError:
        return []
