"""Connexion au dossier racine SharePoint : la version **serveur** des fichiers.

Même fonctionnement qu'audit_validation_finale (``avf.services.sharepoint``) :

Accès principal — ``api`` : connexion par le navigateur
    « Se connecter » ouvre Microsoft Edge (profil dédié à l'outil) sur le
    dossier : l'utilisateur s'y identifie normalement (MFA comprise). La session
    obtenue sert ensuite à interroger l'**API SharePoint** du site
    (``services.sharepoint_rest``). Le profil étant conservé, la connexion
    suivante est silencieuse tant que la session SharePoint est valide. Si l'outil
    ne joint pas SharePoint directement (proxy PAC, inspection SSL…), les appels
    passent par la page SharePoint ouverte dans le navigateur.

Repli — ``webdav`` : si ni Edge ni Chrome ne sont installés
    Le lien devient un chemin réseau ``\\\\hôte@SSL\\DavWWWRoot\\…`` (« Afficher dans
    l'Explorateur de fichiers »). Tout fonctionne alors comme un dossier local.

Les replis « via Excel » d'audit_validation_finale ne sont pas repris : Excel ne
sait pas ouvrir un PPT.
"""

from __future__ import annotations

from collections.abc import Callable
from dataclasses import dataclass
import atexit
import os
import re
import shutil
import threading
import time
from urllib.parse import parse_qs, quote, unquote, urlsplit

from ..models.source import API, WEBDAV, SourceAudit
from . import sharepoint_rest as rest
from .navigateur import (
    NavigateurFerme, NavigateurIndisponible, NavigateurPilote, cookies_pour, trouver_navigateur,
)

_RACINE_WEBDAV = re.compile(r"^\\\\(?P<hote>[^\\@]+)@SSL(?:@\d+)?\\DavWWWRoot(?P<chemin>\\.*)?$", re.I)
_PARTAGE_RESOLUBLE = re.compile(r"^/:[a-z]:/r(/.*)$", re.I)
_PARTAGE_OPAQUE = re.compile(r"^/:[a-z]:/[a-z]/", re.I)


class LienInvalide(ValueError):
    """Le texte saisi n'est pas un lien SharePoint de dossier exploitable."""


class AccesImpossible(RuntimeError):
    """Le dossier SharePoint n'est pas joignable."""


@dataclass(frozen=True)
class LienSharePoint:
    """Dossier SharePoint : hôte et chemin serveur décodé (``/sites/X/Shared Documents/Audit``)."""

    hote: str
    chemin: str

    @property
    def url(self) -> str:
        return f"https://{self.hote}{quote(self.chemin, safe='/')}"

    @property
    def chemin_webdav(self) -> str:
        return f"\\\\{self.hote}@SSL\\DavWWWRoot" + self.chemin.replace("/", "\\")


# ── Analyse du lien saisi ─────────────────────────────────────────
def analyser_lien(texte: str) -> LienSharePoint:
    """Lien collé par l'utilisateur → dossier SharePoint.

    Acceptés : l'adresse du dossier, la barre d'adresse du navigateur
    (``…/Forms/AllItems.aspx?id=…``), un lien ``…/:f:/r/…`` ou ``…/:p:/r/…`` (comme
    ``SP_BASE`` de bp_app), un chemin WebDAV ``\\\\…@SSL\\DavWWWRoot\\…``.
    """
    brut = (texte or "").strip().strip('"').strip()
    if not brut:
        raise LienInvalide("aucun lien saisi")
    webdav = _RACINE_WEBDAV.match(brut)
    if webdav:
        chemin = (webdav.group("chemin") or "").replace("\\", "/")
        return LienSharePoint(webdav.group("hote").lower(), _nettoyer(unquote(chemin)))
    if not re.match(r"^https?://", brut, re.I):
        raise LienInvalide("le lien doit commencer par https:// (adresse SharePoint du dossier racine)")
    morceaux = urlsplit(brut)
    hote = (morceaux.hostname or "").lower()
    if not hote:
        raise LienInvalide("adresse sans nom de serveur")
    chemin = morceaux.path

    identifiant = parse_qs(morceaux.query).get("id") or parse_qs(morceaux.query).get("RootFolder")
    if identifiant:
        return LienSharePoint(hote, _nettoyer(unquote(identifiant[0])))
    if _PARTAGE_OPAQUE.match(chemin) and not _PARTAGE_RESOLUBLE.match(chemin):
        raise LienInvalide(
            "lien de partage sans chemin de dossier — ouvrez le dossier dans SharePoint et "
            "copiez l'adresse de la barre du navigateur"
        )
    partage = _PARTAGE_RESOLUBLE.match(chemin)
    if partage:
        chemin = partage.group(1)
    chemin = unquote(chemin)
    if "/Forms/" in chemin:
        chemin = chemin.split("/Forms/")[0]
    elif chemin.lower().endswith(".aspx"):
        raise LienInvalide("ce lien désigne une page, pas un dossier de documents")
    chemin = _nettoyer(chemin)
    if chemin.count("/") < 2:
        raise LienInvalide("le lien doit désigner un dossier d'une bibliothèque (…/sites/<site>/<bibliothèque>/…)")
    return LienSharePoint(hote, chemin)


def _nettoyer(chemin: str) -> str:
    chemin = "/" + chemin.strip().strip("/")
    return re.sub(r"/{2,}", "/", chemin)


def url_depuis_webdav(chemin: str) -> str | None:
    """``\\\\hôte@SSL\\DavWWWRoot\\…`` → adresse https correspondante (``None`` sinon)."""
    m = _RACINE_WEBDAV.match(chemin or "")
    if not m:
        return None
    return f"https://{m.group('hote').lower()}{quote((m.group('chemin') or '').replace(chr(92), '/'), safe='/')}"


# ── Connexion par le navigateur (accès principal) ─────────────────
_CLIENTS: dict[str, rest.ClientSharePoint] = {}
_VERROU_CLIENTS = threading.Lock()


def client_pour(lien: str) -> rest.ClientSharePoint:
    hote = (urlsplit(lien).hostname or "").lower()
    with _VERROU_CLIENTS:
        client = _CLIENTS.get(hote)
    if client is None:
        raise rest.AuthentificationRequise("pas de session SharePoint : cliquez sur « Se connecter »")
    return client


def enregistrer_client(client: rest.ClientSharePoint) -> None:
    with _VERROU_CLIENTS:
        _CLIENTS[client.hote] = client


def oublier_connexion() -> None:
    """Oublie les sessions de l'outil (mémoire et profil du navigateur dédié)."""
    from .navigateur import dossier_profil
    fermer_navigateurs()
    with _VERROU_CLIENTS:
        _CLIENTS.clear()
    shutil.rmtree(dossier_profil(), ignore_errors=True)


COOKIES_SESSION = ("FedAuth", "rtFa", "SPOIDCRL")   # cookies d'une session SharePoint ouverte
DELAI_ESSAI_S = 15     # délai réseau d'un essai pendant la connexion
# Vérification silencieuse : la page reste sur l'identification (autre site que SharePoint,
# adresse inchangée) depuis ce délai → une saisie est nécessaire : inutile d'attendre la fin.
IDENTIFICATION_REQUISE_S = 2.5


def _transport_navigateur(nav: NavigateurPilote, hote: str):
    """Transport du client REST par le navigateur. Navigateur fermé → :class:`rest.SessionPerdue`
    (une ``AuthentificationRequise``) : l'audit s'arrête proprement au lieu d'échouer commune
    par commune. Les coupures (:class:`navigateur.RelaisInjoignable`) restent des
    ``ConnectionError`` : relancées, puis pause de l'audit."""
    def transport(methode, url, entetes, donnees, delai):
        try:
            return nav.requete(hote, methode, url, entetes, donnees, delai)
        except NavigateurFerme as exc:
            raise rest.SessionPerdue(str(exc)) from exc
    return transport


def connecter_navigateur(
    texte: str,
    on_etape: Callable[[str], None] | None = None,
    interactif: bool = True,
    delai_s: float = 300,
    delai_silencieux_s: float = 15,
    fabrique: Callable[..., NavigateurPilote] = NavigateurPilote,
    client_factory: Callable[[str, dict], rest.ClientSharePoint] = rest.ClientSharePoint,
) -> SourceAudit:
    """Connexion au dossier SharePoint avec l'identité de l'utilisateur, via le navigateur.

    1. Sans fenêtre : le profil dédié a peut-être encore une session valide.
    2. Sinon (``interactif``) : une fenêtre du navigateur s'ouvre sur le dossier ;
       l'utilisateur s'identifie (ou l'est automatiquement) ; dès que la session ouvre
       le dossier par l'API, l'outil est connecté.

    La session est essayée de deux façons : **directement** (cookies du navigateur,
    réseau de l'outil), puis, si SharePoint n'est pas joignable ainsi (proxy PAC,
    inspection SSL, session liée au réseau du navigateur…), **par le navigateur**
    lui-même (``NavigateurPilote.requete``). Dans ce second cas le navigateur reste
    ouvert (réduit) tant que l'outil s'en sert. Les échecs sont dits au fil de l'eau :
    plus d'attente silencieuse.

    Raises:
        LienInvalide: lien inexploitable.
        NavigateurIndisponible: ni Edge ni Chrome.
        NavigateurFerme: fenêtre fermée avant la fin de la connexion.
        AccesImpossible: délai dépassé, dossier introuvable, ou session sans droits.
        rest.AuthentificationRequise: non interactif et aucune session valide.
    """
    lien = analyser_lien(texte)
    dits: set[str] = set()

    def dire(message: str) -> None:
        if on_etape is not None:
            on_etape(message)

    # « Reconnecter » : la session en cours est-elle encore valide ? Alors rien à relancer.
    with _VERROU_CLIENTS:
        deja = _CLIENTS.get(lien.hote)
    if deja is not None:
        try:
            deja.verifier(lien.chemin)
            dire("✅ session SharePoint toujours valide" + (" — accès par le navigateur"
                                                          if deja.transport is not None else ""))
            return SourceAudit(API, lien.url, lien.url)
        except FileNotFoundError as exc:
            raise AccesImpossible(f"connecté à SharePoint, mais le dossier est introuvable : {lien.chemin} "
                                  "— vérifiez le lien (il doit ouvrir le dossier racine dans le navigateur)") from exc
        except Exception:  # noqa: BLE001 — session expirée, navigateur relais fermé, réseau…
            dire("session précédente expirée (ou navigateur fermé) : nouvelle connexion")
    # Le profil du navigateur ne peut être ouvert qu'une fois : le navigateur gardé ouvert
    # (accès par le navigateur) est fermé avant d'en relancer un.
    with _VERROU_CLIENTS:
        _CLIENTS.pop(lien.hote, None)
    fermer_navigateurs()
    echecs_page = [0]       # essais directs refusés alors que la page SharePoint est affichée

    def dire_une_fois(message: str) -> None:
        if message not in dits:
            dits.add(message)
            dire(message)

    def verifier(client: rest.ClientSharePoint) -> rest.ClientSharePoint:
        try:
            client.verifier(lien.chemin)
        except FileNotFoundError as exc:
            raise AccesImpossible(
                f"connecté à SharePoint, mais le dossier est introuvable : {lien.chemin} "
                "— vérifiez le lien (il doit ouvrir le dossier racine dans le navigateur)"
            ) from exc
        return client

    def essayer(nav: NavigateurPilote) -> tuple[rest.ClientSharePoint | None, bool]:
        """``(client, par le navigateur ?)`` ; ``(None, False)`` : pas encore connecté."""
        erreur = None
        cookies = cookies_pour(nav.cookies(), lien.hote)
        page_sur = getattr(nav, "page_sur", None)
        if (not any(c in cookies for c in COOKIES_SESSION)
                and (page_sur is None or page_sur(lien.hote) is None)):
            # Ni session ni page SharePoint (identification en cours) : aucun appel à l'API,
            # qui échouerait forcément (comme dispatch_data_by_id).
            return None, False
        try:
            client = client_factory(lien.hote, cookies)
            client.delai_s = min(client.delai_s, DELAI_ESSAI_S)   # pas d'attente d'une minute par essai
            client = verifier(client)
            client.delai_s = 60
            return client, False
        except (AccesImpossible, NavigateurFerme, NavigateurIndisponible):
            raise
        except rest.AuthentificationRequise as exc:
            erreur = exc
        except (OSError, RuntimeError) as exc:              # proxy, SSL, réseau…
            erreur = exc
        # La page SharePoint s'affiche dans le navigateur : l'utilisateur y est connecté.
        if page_sur is None or page_sur(lien.hote) is None:
            if isinstance(erreur, OSError) and not isinstance(erreur, rest.AuthentificationRequise):
                dire_une_fois(f"⚠ SharePoint injoignable directement par l'outil : {_texte_erreur(erreur)}")
            return None, False
        echecs_page[0] += 1
        if echecs_page[0] < 2:          # la session vient peut-être juste d'être établie : on réessaie
            return None, False
        dire_une_fois("🌐 SharePoint est ouvert dans le navigateur, mais l'outil ne l'atteint pas directement "
                      f"({_texte_erreur(erreur)}) — essai en passant par le navigateur…")
        client = client_factory(lien.hote, {})
        client.transport = _transport_navigateur(nav, lien.hote)
        try:
            return verifier(client), True
        except (AccesImpossible, NavigateurFerme):
            raise
        except rest.SessionPerdue as exc:
            raise NavigateurFerme(str(exc)) from exc
        except rest.AuthentificationRequise:
            return None, False                               # identification pas finie
        except (OSError, RuntimeError) as exc:
            dire_une_fois(f"⚠ même par le navigateur, SharePoint ne répond pas : {_texte_erreur(exc)}")
            return None, False

    def attendre(nav: NavigateurPilote, limite_s: float, pas_s: float, silencieux: bool = False):
        fin = time.monotonic() + limite_s
        bloquee = ("", 0.0)               # (adresse de la page d'identification, depuis quand)
        while time.monotonic() < fin:
            if not nav.ouvert():
                raise NavigateurFerme("fenêtre du navigateur fermée avant la fin de la connexion")
            client, par_navigateur = essayer(nav)
            if client is not None:
                return client, par_navigateur
            if silencieux:
                adresse = getattr(nav, "url_courante", lambda: "")() or ""
                hote = (urlsplit(adresse).hostname or "").lower()
                if not hote or hote == lien.hote:
                    bloquee = ("", 0.0)
                elif adresse != bloquee[0]:
                    bloquee = (adresse, time.monotonic())
                elif time.monotonic() - bloquee[1] >= IDENTIFICATION_REQUISE_S:
                    return None, False        # page d'identification qui attend une saisie
            time.sleep(pas_s)
        return None, False

    def ouvrir(visible: bool) -> NavigateurPilote:
        nav = fabrique(lien.url, visible=visible)
        nav.__enter__()
        return nav

    def finir(nav: NavigateurPilote, client, par_navigateur: bool) -> None:
        if par_navigateur:
            garder_navigateur(lien.hote, nav)
        elif client is not None:
            # Connecté en direct : le navigateur ne sert plus ; sa fermeture (quelques secondes,
            # le temps d'enregistrer la session) se fait en arrière-plan. Le prochain lancement
            # attend au besoin qu'il ait libéré le profil.
            threading.Thread(target=nav.__exit__, args=(None, None, None), daemon=True).start()
        else:
            nav.__exit__(None, None, None)         # le profil doit être libre pour la fenêtre visible

    dire("vérification d'une session SharePoint existante…")
    nav = ouvrir(False)
    try:
        client, par_navigateur = attendre(nav, delai_silencieux_s, 0.5, silencieux=True)
    except BaseException:
        nav.__exit__(None, None, None)
        raise
    finir(nav, client, par_navigateur)
    if client is None:
        if not interactif:
            raise rest.AuthentificationRequise("connexion SharePoint requise : cliquez sur « Se connecter »")
        dire("🔑 identifiez-vous dans la fenêtre du navigateur (compte professionnel) — "
             "cochez « Rester connecté » pour ne plus avoir à le faire")
        nav = ouvrir(True)
        try:
            client, par_navigateur = attendre(nav, delai_s, 1.0)
            if client is None:
                raise AccesImpossible(f"connexion SharePoint non terminée en {delai_s / 60:.0f} min"
                                      + (" — " + " ; ".join(sorted(dits)) if dits else ""))
        except BaseException:
            nav.__exit__(None, None, None)
            raise
        finir(nav, client, par_navigateur)
        if par_navigateur:
            getattr(nav, "reduire", lambda: None)()
            dire("✅ identification réussie — l'outil passe par le navigateur pour joindre SharePoint : "
                 "laissez sa fenêtre ouverte (elle est réduite)")
        else:
            dire("✅ identification réussie — fermeture du navigateur")
    elif par_navigateur:
        dire("✅ session SharePoint retrouvée — accès par le navigateur (fenêtre invisible)")
    enregistrer_client(client)
    return SourceAudit(API, lien.url, lien.url)


_NAVIGATEURS: dict[str, NavigateurPilote] = {}


def garder_navigateur(hote: str, nav: NavigateurPilote) -> None:
    with _VERROU_CLIENTS:
        ancien = _NAVIGATEURS.pop(hote, None)
        _NAVIGATEURS[hote] = nav
    if ancien is not None and ancien is not nav:
        ancien.__exit__(None, None, None)


def fermer_navigateurs() -> None:
    with _VERROU_CLIENTS:
        navs = list(_NAVIGATEURS.values())
        _NAVIGATEURS.clear()
    for nav in navs:
        try:
            nav.__exit__(None, None, None)
        except Exception:  # noqa: BLE001
            pass


atexit.register(fermer_navigateurs)


def _texte_erreur(exc: BaseException | None) -> str:
    if exc is None:
        return "raison inconnue"
    raison = getattr(exc, "reason", None)
    texte = str(raison if raison is not None and not isinstance(exc, rest.AuthentificationRequise) else exc)
    return (texte or exc.__class__.__name__).split("\n")[0][:200]


def navigateur_disponible() -> bool:
    return trouver_navigateur() is not None


# ── Connexion de repli (sans navigateur) : WebDAV ─────────────────
def connecter(texte: str, delai_s: float = 45, est_dossier: Callable[[str], bool] | None = None) -> SourceAudit:
    """Accès direct WebDAV au dossier SharePoint.

    Raises:
        LienInvalide: lien inexploitable.
        AccesImpossible: WebDAV refusé (avec la marche à suivre).
    """
    lien = analyser_lien(texte)
    webdav = lien.chemin_webdav
    ok, erreur = _avec_delai(lambda: (est_dossier or _dossier_accessible)(webdav), delai_s)
    if ok:
        return SourceAudit(WEBDAV, webdav, lien.url)
    raise AccesImpossible(
        f"dossier SharePoint injoignable — accès direct refusé : {_cause_webdav(erreur)}\n\n"
        f"Accès direct (WebDAV) : {webdav}\n"
        "• Installez Microsoft Edge ou Google Chrome : la connexion par le navigateur est l'accès principal.\n"
        "• Ou ouvrez le dossier dans SharePoint avec Edge, puis « Afficher dans l'Explorateur de fichiers ».\n"
        "• Ou synchronisez la bibliothèque avec OneDrive et choisissez « Dossier local »."
    )


def _dossier_accessible(chemin: str) -> bool:
    os.listdir(chemin)
    return True


def _cause_webdav(erreur: str | None) -> str:
    if erreur == "delai":
        return "le serveur n'a pas répondu à temps"
    texte = (erreur or "accès refusé ou dossier introuvable").strip()
    if "sites approuvés" in texte or "trusted sites" in texte.lower():
        return ("Windows n'a pas de session SharePoint pour l'accès direct (erreur 224) — "
                "ouvrez le dossier dans Edge puis « Afficher dans l'Explorateur de fichiers »")
    return texte


def _avec_delai(fonction: Callable[[], bool], delai_s: float) -> tuple[bool, str | None]:
    resultat: list = []

    def tache():
        try:
            resultat.append((bool(fonction()), None))
        except OSError as exc:
            resultat.append((False, exc.strerror or str(exc)))
        except Exception as exc:  # noqa: BLE001
            resultat.append((False, str(exc)))

    fil = threading.Thread(target=tache, daemon=True, name="cep-webdav")
    fil.start()
    fil.join(delai_s)
    return resultat[0] if resultat else (False, "delai")
