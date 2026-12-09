"""Coupures réseau et limitation de débit SharePoint : relances, pause, reprise, abandon."""

from __future__ import annotations

import threading
import urllib.error

import pytest

from cep.models import ColonnesCible
from cep.services import sharepoint_rest as rest
from cep.services.audit import GardeReseau, auditer_communes
from cep.services.sharepoint_rest import ClientSharePoint, ReseauIndisponible

from .test_sharepoint import HOTE, RACINE_SRV, FauxSharePoint, acces_api, serveur  # noqa: F401 (fixture)

DNS = urllib.error.URLError(OSError(11001, "getaddrinfo failed"))


class Coupure:
    """Faux serveur qui échoue (DNS) tant que ``coupe`` est vrai, ou ``n`` fois de suite."""

    def __init__(self, serveur, n: int = 0, code: int | None = None, retry_after: str | None = None):
        self.serveur, self.n, self.code, self.retry_after = serveur, n, code, retry_after
        self.coupe = False
        self.echecs = 0
        self._verrou = threading.Lock()

    def __call__(self, *args):
        with self._verrou:
            if self.coupe or self.n > 0:
                self.n -= 1
                self.echecs += 1
                if self.code:
                    return self.code, b"{}", ({"Retry-After": self.retry_after} if self.retry_after else {})
                raise DNS
        return self.serveur(*args)


def client(transport, attentes=(0, 0, 0)):
    c = ClientSharePoint(HOTE, {}, transport=transport)
    c.attentes_s = attentes
    c.dormies = []
    c.dormir = c.dormies.append
    return c


def test_coupure_breve_relancee(serveur):
    c = client(Coupure(serveur, n=2))
    assert c.dossier_existe(RACINE_SRV)
    assert c.transport.echecs == 2


def test_coupure_longue_reseau_indisponible(serveur):
    c = client(Coupure(serveur, n=99))
    with pytest.raises(ReseauIndisponible, match="getaddrinfo"):
        c.dossier_existe(RACINE_SRV)
    assert c.transport.echecs == 4                     # 1 essai + 3 relances


def test_limitation_429_respecte_retry_after(serveur):
    c = client(Coupure(serveur, n=1, code=429, retry_after="7"))
    assert c.dossier_existe(RACINE_SRV)
    assert c.dormies == [7]


def test_404_jamais_relance(serveur):
    c = client(serveur)
    with pytest.raises(FileNotFoundError):
        c.fichiers(f"{RACINE_SRV}/inexistant")
    assert c.dormies == []


def test_sonder(serveur):
    coupure = Coupure(serveur)
    c = client(coupure)
    assert c.sonder(RACINE_SRV)
    coupure.coupe = True
    assert not c.sonder(RACINE_SRV)
    assert coupure.echecs == 1                         # un seul essai, sans attente


def _acces(coupure):
    acces = acces_api(coupure.serveur)
    acces.client = client(coupure)
    return acces


def test_audit_en_pause_puis_reprise(serveur):
    """La coupure survient pendant l'audit : rien n'est marqué en échec, tout est relancé."""
    coupure = Coupure(serveur)
    etats = []
    with _acces(coupure) as acces:
        acces._arbo()                                  # chargée avant la coupure
        sondes = iter([False, False, True])

        def sonder():
            ok = next(sondes)
            coupure.coupe = not ok
            return ok
        garde = GardeReseau(sonder, sonde_s=0, attente_max_s=60, on_etat=etats.append)
        coupure.coupe = True
        r = auditer_communes(["04001", "2A004"], None, acces, ColonnesCible(), paralleles=2, garde=garde)
    assert [c.commune for c in r.communes] == ["04001", "2A004"]
    assert not r.en_echec and not r.non_auditees_reseau
    assert r.nb_vierges == 1
    assert etats[0] == "coupure" and "retabli" in etats and "abandon" not in etats


def test_audit_abandon_si_coupure_trop_longue(serveur):
    coupure = Coupure(serveur)
    with _acces(coupure) as acces:
        acces._arbo()
        coupure.coupe = True
        garde = GardeReseau(lambda: False, sonde_s=0, attente_max_s=0)
        r = auditer_communes(["04001", "2A004", "05001"], None, acces, ColonnesCible(), paralleles=1,
                             garde=garde)
    assert r.non_auditees_reseau == ["04001", "2A004", "05001"]
    assert all("à relancer" in c.message for c in r.communes)
    assert garde.abandon


def test_ppt_jamais_classe_illisible_pour_une_coupure(serveur):
    """Avant : une coupure pendant la lecture des PPT les marquait « illisibles »."""
    coupure = Coupure(serveur)
    with _acces(coupure) as acces:
        acces._arbo()
        original = acces.ouvrir_ppt

        def ouvrir(ref):
            coupure.coupe = True
            return original(ref)
        acces.ouvrir_ppt = ouvrir
        sondes = iter([True] * 10)

        def sonder():
            coupure.coupe = False
            acces.ouvrir_ppt = original
            return next(sondes)
        r = auditer_communes(["04001"], None, acces, ColonnesCible(),
                             garde=GardeReseau(sonder, sonde_s=0, attente_max_s=60))
    c = r.communes[0]
    assert c.lisible and c.nb_vierges == 1 and c.nb_avec_image == 2


def test_arborescence_chargee_une_seule_fois(serveur):
    with acces_api(serveur) as acces:
        rest_requetes = len(serveur.requetes)
        threads = [threading.Thread(target=acces.trouver_audit, args=("04001",)) for _ in range(6)]
        for t in threads:
            t.start()
        for t in threads:
            t.join()
        listes_dep = [u for u in serveur.requetes[rest_requetes:] if "$expand=Files" in u]
    assert len(listes_dep) == len({u for u in listes_dep})   # pas de rechargement en double


def test_verification_de_connexion_sans_relance(serveur):
    """La connexion sonde en boucle puis bascule sur le navigateur : chaque sonde = 1 essai."""
    coupure = Coupure(serveur, n=99)
    c = client(coupure, attentes=(2, 5, 10, 20, 30, 30))
    with pytest.raises(ReseauIndisponible):
        c.verifier(RACINE_SRV)
    assert coupure.echecs == 1 and c.dormies == []


def test_connexion_navigateur_bascule_vite(serveur, monkeypatch):
    """Accès direct impossible (proxy, SSL…) : bascule sur le navigateur sans attentes de relance."""
    from cep.services import sharepoint

    class Nav:
        cookies = staticmethod(lambda: [])
        def __init__(self, *a, **k): pass
        def __enter__(self): return self
        def __exit__(self, *a): return False
        def ouvert(self): return True
        def page_sur(self, hote): return object()
        def requete(self, hote, *args): return serveur(*args)

    dormies = []

    def fabrique(hote, cookies):
        c = ClientSharePoint(hote, cookies, transport=None)
        c.dormir = dormies.append
        c._echange_unique = lambda *a: (_ for _ in ()).throw(rest._Passager(DNS.reason)) \
            if c.transport is None else ClientSharePoint._echange_unique(c, *a)
        return c
    monkeypatch.setattr(sharepoint, "garder_navigateur", lambda *a: None)
    monkeypatch.setattr(sharepoint, "fermer_navigateurs", lambda: None)
    monkeypatch.setattr(sharepoint.time, "sleep", lambda s: None)
    sharepoint.oublier_connexion()
    src = sharepoint.connecter_navigateur(f"https://{HOTE}{RACINE_SRV}", fabrique=Nav, client_factory=fabrique)
    assert src.lien and dormies == []
    sharepoint.oublier_connexion()


def test_sans_session_la_fenetre_de_connexion_s_ouvre_vite(monkeypatch):
    """Page bloquée sur l'écran Microsoft : la phase sans fenêtre s'arrête en ~2 s, pas 15 s."""
    from cep.services import sharepoint

    horloge = [0.0]
    monkeypatch.setattr(sharepoint.time, "monotonic", lambda: horloge[0])
    monkeypatch.setattr(sharepoint.time, "sleep", lambda s: horloge.__setitem__(0, horloge[0] + s))
    monkeypatch.setattr(sharepoint, "fermer_navigateurs", lambda: None)

    class Nav:
        def __init__(self, *a, **k): pass
        def __enter__(self): return self
        def __exit__(self, *a): return False
        def ouvert(self): return True
        def cookies(self): return []
        def page_sur(self, hote): return None
        def url_courante(self): return "https://login.microsoftonline.com/x/oauth2/authorize?client_id=y"

    def fabrique(hote, cookies):
        c = ClientSharePoint(hote, cookies, transport=lambda *a: (401, b"{}", {}))
        return c
    sharepoint.oublier_connexion()
    with pytest.raises(rest.AuthentificationRequise):
        sharepoint.connecter_navigateur(f"https://{HOTE}{RACINE_SRV}", interactif=False, fabrique=Nav,
                                        client_factory=fabrique)
    assert horloge[0] <= 3.0


def test_requete_navigateur_redirigee_vers_identification_sans_attendre(monkeypatch):
    """L'onglet SharePoint part vers login.microsoftonline.com pendant l'essai « par le
    navigateur » : avant, 20 s d'attente inutile ; désormais statut 0 (identification) aussitôt."""
    import json as _json
    import time
    from cep.services import navigateur as navmod

    class WsPasPrete:
        def __init__(self, *a, **k): pass
        def __enter__(self): return self
        def __exit__(self, *a): return False
        def appel(self, *a, **k):
            return {"result": {"value": _json.dumps({"pas_prete": True})}}

    monkeypatch.setattr(navmod, "_WebSocket", WsPasPrete)
    nav = object.__new__(navmod.NavigateurPilote)
    pages = iter([{"webSocketDebuggerUrl": "ws://x"}, None])     # puis l'onglet a quitté SharePoint
    monkeypatch.setattr(nav, "ouvert", lambda: True, raising=False)
    monkeypatch.setattr(nav, "page_sur", lambda hote: next(pages), raising=False)
    monkeypatch.setattr(nav, "_pages", lambda: [{"webSocketDebuggerUrl": "ws://x",
                                                 "url": "https://login.microsoftonline.com/common"}],
                        raising=False)
    debut = time.monotonic()
    statut, corps, _ = nav.requete("x.sharepoint.com", "GET", "https://x.sharepoint.com/_api/web")
    assert statut == 0 and corps == b""
    assert time.monotonic() - debut < 1
