"""Accès au dossier SharePoint par son API (REST), avec la session ouverte dans le navigateur.

Repris d'audit_validation_finale (``avf.services.sharepoint_rest``), en **lecture
seule** : cet outil n'écrit jamais sur SharePoint.

    GET {site}/_api/web/GetFolderByServerRelativePath(decodedurl='…')/Folders
    GET {site}/_api/web/GetFolderByServerRelativePath(decodedurl='…')/Files
    GET {site}/_api/web/GetFileByServerRelativePath(decodedurl='…')/$value

La lecture d'un PPT ajoute l'en-tête ``Range`` à la dernière requête
(cf. ``services.lecture_distante``) : quelques Ko au lieu de 2 Mo par PPT.
"""

from __future__ import annotations

from concurrent.futures import ThreadPoolExecutor
from datetime import datetime
import json
import re
import threading
import time
import urllib.error
import urllib.request
from urllib.parse import quote, unquote, urlsplit

from ..constantes import EXTENSION_AUDIT, PREFIXE_AUDIT, est_dossier_departement
from . import lecture_distante

_MOTIF_DATE_NOM = re.compile(r"\d{4}-\d{2}-\d{2}|\d{2}[/-]\d{2}[/-]\d{4}")
_SITE = re.compile(r"^/(sites|teams|personal|portals)/[^/]+", re.I)


class AuthentificationRequise(PermissionError):
    """La session SharePoint est absente, expirée, ou n'ouvre pas ce dossier."""


class TelechargementInterdit(PermissionError):
    """Accès conditionnel de l'organisation : téléchargement interdit depuis cet appareil."""

    EXPLICATION = (
        "Votre organisation interdit le téléchargement des fichiers SharePoint depuis cet "
        "appareil (accès conditionnel : poste non géré). La liste des dossiers reste lisible, "
        "mais pas le contenu des fichiers audit ni des PPT.\n\n"
        "• Utilisez l'outil sur un poste de l'entreprise (géré), ou\n"
        "• demandez à votre service informatique d'enregistrer ce poste ou d'autoriser cet usage, ou\n"
        "• auditez une copie locale des fichiers (source « Dossier local »)."
    )


def site_de(chemin_serveur: str) -> str:
    correspondance = _SITE.match(chemin_serveur)
    return correspondance.group(0) if correspondance else ""


def chemin_serveur(url: str) -> str:
    """Adresse https d'un dossier ou d'un fichier → chemin serveur décodé."""
    return unquote(urlsplit(url).path).rstrip("/")


class ClientSharePoint:
    """Appels en lecture à l'API SharePoint, avec les cookies de la session navigateur."""

    def __init__(self, hote: str, cookies: dict[str, str], delai_s: float = 60, base: str | None = None,
                 transport=None):
        """``transport`` (facultatif) : ``(méthode, url, en-têtes, données, délai) → (statut, corps,
        en-têtes)`` — les requêtes passent alors par le navigateur."""
        self.transport = transport
        self.hote = hote.lower()
        self.cookies = dict(cookies)
        self.delai_s = delai_s
        self.base = (base or f"https://{self.hote}").rstrip("/")
        self._arborescences: dict[str, tuple[float, dict[str, list[dict]]]] = {}
        self._verrou_arbo = threading.Lock()

    # ── Requêtes ──────────────────────────────────────────────────
    def _requete(self, chemin: str, binaire: bool = False) -> bytes:
        return self._echange(chemin, binaire=binaire)[0]

    def _echange(self, chemin: str, binaire: bool = False, entetes: dict | None = None) -> tuple[bytes, dict]:
        accept = {"Accept": "application/octet-stream" if binaire else "application/json;odata=nometadata"}
        if self.transport is not None:
            statut, corps, reponse = self.transport("GET", f"{self.base}{chemin}", {**accept, **(entetes or {})},
                                                    None, self.delai_s)
            if statut == 0:
                raise AuthentificationRequise("session SharePoint absente ou expirée")
            if statut >= 400:
                self._erreur(statut, corps.decode("utf-8", errors="replace"), "", chemin)
            return corps, reponse
        requete = urllib.request.Request(f"{self.base}{chemin}", method="GET", headers={
            "Cookie": "; ".join(f"{k}={v}" for k, v in self.cookies.items()),
            **accept,
            "User-Agent": "CheckEmptyPpts",
            **(entetes or {}),
        })
        try:
            with urllib.request.urlopen(requete, timeout=self.delai_s) as reponse:
                if urlsplit(reponse.geturl()).hostname != urlsplit(self.base).hostname:
                    raise AuthentificationRequise("session SharePoint absente ou expirée")
                return reponse.read(), dict(reponse.headers.items())
        except urllib.error.HTTPError as exc:
            self._erreur(exc.code, _corps(exc), exc.reason, chemin)

    @staticmethod
    def _erreur(code: int, corps: str, raison, chemin: str):
        message = _message_erreur(corps, raison)
        if code == 403 and "conditionalaccesspolicyenforced" in corps.lower():
            raise TelechargementInterdit(
                f"téléchargement interdit depuis cet appareil par les stratégies de l'organisation "
                f"({message})") from None
        if code in (401, 403):
            raise AuthentificationRequise(
                "session SharePoint absente ou expirée (ou droits insuffisants sur ce dossier)") from None
        if code == 404:
            raise FileNotFoundError(f"introuvable sur SharePoint : {chemin}") from None
        raise OSError(f"SharePoint a répondu {code} : {message}") from None

    def _api(self, chemin_serveur: str, ressource: str, suite: str = "") -> str:
        valeur = quote(chemin_serveur.replace("'", "''"), safe="/")
        return f"{site_de(chemin_serveur)}/_api/web/{ressource}(decodedurl='{valeur}'){suite}"

    def _json(self, chemin: str) -> dict:
        return json.loads(self._requete(chemin).decode("utf-8"))

    # ── Dossiers et fichiers ──────────────────────────────────────
    def dossier_existe(self, chemin_serveur: str) -> bool:
        try:
            return bool(self._json(self._api(chemin_serveur, "GetFolderByServerRelativePath",
                                              "?$select=Exists")).get("Exists"))
        except FileNotFoundError:
            return False

    def verifier(self, chemin_serveur: str) -> None:
        if not self.dossier_existe(chemin_serveur):
            raise FileNotFoundError(f"dossier introuvable sur SharePoint : {chemin_serveur}")

    def dossiers(self, chemin_serveur: str) -> list[str]:
        donnees = self._json(self._api(chemin_serveur, "GetFolderByServerRelativePath",
                                       "/Folders?$select=Name&$top=5000"))
        return sorted(d["Name"] for d in donnees.get("value", []))

    def fichiers(self, chemin_serveur: str) -> list[dict]:
        """``[{"Name", "TimeLastModified", "Length"}]`` des fichiers d'un dossier, triés par nom."""
        donnees = self._json(self._api(chemin_serveur, "GetFolderByServerRelativePath",
                                       "/Files?$select=Name,TimeLastModified,Length&$top=5000"))
        return sorted(donnees.get("value", []), key=lambda f: f["Name"])

    def dossiers_et_fichiers(self, chemin_serveur: str) -> dict[str, list[dict]]:
        donnees = self._json(self._api(
            chemin_serveur, "GetFolderByServerRelativePath",
            "/Folders?$select=Name,Files/Name,Files/TimeLastModified&$expand=Files&$top=5000",
        ))
        return {d["Name"]: sorted(d.get("Files", []), key=lambda f: f["Name"]) for d in donnees.get("value", [])}

    def telecharger(self, chemin_fichier: str, destination: str) -> str:
        contenu = self._requete(self._api(chemin_fichier, "GetFileByServerRelativePath", "/$value"),
                                binaire=True)
        with open(destination, "wb") as f:
            f.write(contenu)
        return destination

    def ouvrir_par_plages(self, chemin_fichier: str):
        """Objet fichier « seekable » lu par plages HTTP (``Range``), pour ``zipfile``."""
        adresse = self._api(chemin_fichier, "GetFileByServerRelativePath", "/$value")

        def lire(plage: str | None) -> tuple[bytes, dict]:
            try:
                return self._echange(adresse, binaire=True, entetes={"Range": plage} if plage else None)
            except OSError as exc:
                if plage and " 416 " in f" {exc} ":           # plage refusée : fichier entier
                    return self._echange(adresse, binaire=True)
                raise
        return lecture_distante.ouvrir(lire, nom=chemin_fichier.rsplit("/", 1)[-1])

    def arborescence(self, racine: str, forcer: bool = False, age_max_s: float = 600,
                     paralleles: int = 8) -> dict[str, list[dict]]:
        """``{CODE COMMUNE: [fichiers]}`` de ``<racine>/Dep<XX>/<commune>``, gardé en mémoire.

        Une requête pour la liste des ``Dep<XX>``, puis une par ``Dep<XX>`` (ses communes
        **et** leurs fichiers ensemble), en parallèle. ``DepLAPOSTE`` n'est pas un
        département : il n'est parcouru que si ``racine`` le désigne (option La Poste).
        """
        with self._verrou_arbo:
            memo = self._arborescences.get(racine)
            if memo and not forcer and time.monotonic() - memo[0] < age_max_s:
                return memo[1]
        departements = [d for d in self.dossiers(racine) if est_dossier_departement(d)]
        with ThreadPoolExecutor(max_workers=max(1, min(paralleles, len(departements) or 1))) as pool:
            contenus = list(pool.map(lambda d: self.dossiers_et_fichiers(f"{racine}/{d}"), departements))
        arbo: dict[str, list[dict]] = {}
        for contenu in contenus:
            for code, fichiers in contenu.items():
                arbo[code.upper()] = fichiers
        with self._verrou_arbo:
            self._arborescences[racine] = (time.monotonic(), arbo)
        return arbo

    def url(self, chemin_serveur: str) -> str:
        return f"https://{self.hote}{quote(chemin_serveur, safe='/')}"


# ── Règles des fichiers audit, appliquées aux listes de l'API ─────
def fichier_audit(fichiers: list[dict]) -> str | None:
    """Premier ``audit_*.xlsx`` par ordre de nom."""
    return next((f["Name"] for f in fichiers if _est_audit(f["Name"])), None)


def copies_de_conflit(fichiers: list[dict]) -> list[tuple[str, str]]:
    principal = fichier_audit(fichiers)
    resultat = []
    for f in fichiers:
        if _est_audit(f["Name"]) and f["Name"] != principal:
            date = _MOTIF_DATE_NOM.search(f["Name"])
            resultat.append((f["Name"], date.group(0) if date else _date(f.get("TimeLastModified"))))
    return resultat


def lister_communes(client: ClientSharePoint, racine: str, forcer: bool = True):
    """``[(code, département, a_fichier)]`` de toutes les communes ``<racine>/Dep<XX>/<commune>``."""
    return sorted(
        (code, code[:2], fichier_audit(fichiers) is not None)
        for code, fichiers in client.arborescence(racine, forcer=forcer).items()
    )


def _est_audit(nom: str) -> bool:
    return nom.startswith(PREFIXE_AUDIT) and nom.endswith(EXTENSION_AUDIT) and not nom.startswith("~$")


def _date(horodatage: str | None) -> str:
    try:
        return datetime.fromisoformat(str(horodatage).replace("Z", "+00:00")).astimezone().strftime("%d/%m/%Y %H:%M")
    except ValueError:
        return "date inconnue"


def _corps(exc: urllib.error.HTTPError) -> str:
    try:
        return exc.read().decode("utf-8", errors="replace")
    except Exception:  # noqa: BLE001
        return ""


def _message_erreur(corps: str, raison: str = "") -> str:
    try:
        donnees = json.loads(corps)
    except ValueError:
        return raison or corps[:200]
    message = donnees.get("odata.error", {}).get("message", {})
    if isinstance(message, dict) and message.get("value"):
        return message["value"]
    erreur = donnees.get("error", {})
    return erreur.get("message") or str(donnees)[:200]
