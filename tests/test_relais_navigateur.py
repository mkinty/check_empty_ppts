"""Relais « par le navigateur » : ``TypeError: Failed to fetch`` est une coupure passagère.

Avant : au-delà d'environ 3 000 communes, l'onglet SharePoint relais ne joignait plus
SharePoint (``Failed to fetch``) ; l'erreur, un simple ``OSError``, n'était ni relancée ni
reconnue comme une coupure : les 3 600 communes suivantes échouaient en quelques secondes
(« fichier audit illisible », PPT « illisibles »).
"""

from __future__ import annotations

import json
import threading
import time

import pytest

from cep.services import navigateur as navmod
from cep.services import sharepoint
from cep.services import sharepoint_rest as rest
from cep.services.navigateur import NavigateurFerme, RelaisInjoignable

HOTE = "x.sharepoint.com"
PAGE = {"webSocketDebuggerUrl": "ws://127.0.0.1:1/page", "url": f"https://{HOTE}/sites/s/Docs"}
ECHEC_FETCH = {"exceptionDetails": {"text": "Uncaught (in promise)",
                                    "exception": {"description": "TypeError: Failed to fetch\n    at <anonymous>"}}}


def reponse_ok(statut=200, corps=b"{}"):
    import base64
    return {"result": {"value": json.dumps({"statut": statut, "entetes": {},
                                            "corps": base64.b64encode(corps).decode()})}}


class FauxWs:
    """WebSocket CDP factice : ``reponses`` (une fonction ``(methode, params) → résultat``)."""
    reponses = None
    appels: list = []
    verrou = threading.Lock()

    def __init__(self, adresse, delai_s=15):
        self.adresse = adresse

    def __enter__(self):
        return self

    def __exit__(self, *a):
        return False

    def appel(self, methode, params):
        with FauxWs.verrou:
            FauxWs.appels.append((methode, params.get("url")))
        return FauxWs.reponses(methode, params)


@pytest.fixture
def nav(monkeypatch):
    FauxWs.appels = []
    monkeypatch.setattr(navmod, "_WebSocket", FauxWs)
    n = object.__new__(navmod.NavigateurPilote)
    n.url = PAGE["url"]
    monkeypatch.setattr(n, "ouvert", lambda: True, raising=False)
    monkeypatch.setattr(n, "page_sur", lambda hote: PAGE, raising=False)
    monkeypatch.setattr(n, "_pages", lambda: [PAGE], raising=False)
    return n


def methodes():
    return [m for m, _ in FauxWs.appels]


def test_failed_to_fetch_est_une_coupure_passagere(nav):
    FauxWs.reponses = lambda m, p: ECHEC_FETCH
    with pytest.raises(RelaisInjoignable, match="Failed to fetch") as exc:
        nav.requete(HOTE, "GET", f"https://{HOTE}/_api/web")
    assert isinstance(exc.value, ConnectionError)          # relancée par le client REST


def test_client_relance_puis_reseau_indisponible(nav):
    """Le client REST relance « Failed to fetch » puis lève ReseauIndisponible (→ pause de l'audit)."""
    FauxWs.reponses = lambda m, p: ECHEC_FETCH
    client = rest.ClientSharePoint(HOTE, {}, transport=sharepoint._transport_navigateur(nav, HOTE))
    client.attentes_s, client.dormir = (0, 0, 0), lambda s: None
    with pytest.raises(rest.ReseauIndisponible, match="Failed to fetch"):
        client.dossier_existe("/sites/s/Docs")
    assert methodes().count("Runtime.evaluate") == 4         # 1 essai + 3 relances


def test_coupure_breve_absorbee(nav):
    essais = iter([ECHEC_FETCH, ECHEC_FETCH, reponse_ok(corps=b'{"Exists": true}')])
    FauxWs.reponses = lambda m, p: next(essais)
    client = rest.ClientSharePoint(HOTE, {}, transport=sharepoint._transport_navigateur(nav, HOTE))
    client.attentes_s, client.dormir = (0, 0, 0), lambda s: None
    assert client.dossier_existe("/sites/s/Docs")


def test_onglet_recharge_apres_plusieurs_echecs(nav, monkeypatch):
    """Un onglet resté en erreur (ou saturé) ne se rétablit pas seul : il est rechargé, au plus
    une fois par RECHARGEMENT_MIN_S."""
    FauxWs.reponses = lambda m, p: {} if m == "Page.reload" else ECHEC_FETCH
    for _ in range(navmod.ECHECS_AVANT_RECHARGEMENT * 3):
        with pytest.raises(RelaisInjoignable):
            nav.requete(HOTE, "GET", f"https://{HOTE}/_api/web")
    assert methodes().count("Page.reload") == 1
    # Plus tard, toujours en échec : nouveau rechargement.
    nav._relais().dernier_rechargement -= navmod.RECHARGEMENT_MIN_S
    for _ in range(navmod.ECHECS_AVANT_RECHARGEMENT):
        with pytest.raises(RelaisInjoignable):
            nav.requete(HOTE, "GET", f"https://{HOTE}/_api/web")
    assert methodes().count("Page.reload") == 2


def test_un_succes_remet_le_compteur_a_zero(nav):
    reponses = iter([ECHEC_FETCH, ECHEC_FETCH, reponse_ok()] + [ECHEC_FETCH, ECHEC_FETCH, reponse_ok()])
    FauxWs.reponses = lambda m, p: next(reponses)
    for _ in range(2):
        for _ in range(2):
            with pytest.raises(RelaisInjoignable):
                nav.requete(HOTE, "GET", f"https://{HOTE}/_api/web")
        assert nav.requete(HOTE, "GET", f"https://{HOTE}/_api/web")[0] == 200
    assert "Page.reload" not in methodes()


def test_onglet_en_erreur_renvoye_vers_sharepoint(nav, monkeypatch):
    """Après une coupure, l'onglet affiche « chrome-error://… » : il est renvoyé vers la
    dernière page SharePoint, et l'échec est passager (pas « reconnectez-vous »)."""
    erreur = {"webSocketDebuggerUrl": "ws://127.0.0.1:1/page", "url": "chrome-error://chromewebdata/"}
    monkeypatch.setattr(nav, "page_sur", lambda hote: None, raising=False)
    monkeypatch.setattr(nav, "_pages", lambda: [erreur], raising=False)
    FauxWs.reponses = lambda m, p: {}
    with pytest.raises(RelaisInjoignable, match="en erreur"):
        nav.requete(HOTE, "GET", f"https://{HOTE}/_api/web")
    assert FauxWs.appels == [("Page.navigate", PAGE["url"])]


def test_onglet_sur_l_identification_statut_0(nav, monkeypatch):
    login = {"webSocketDebuggerUrl": "ws://x", "url": "https://login.microsoftonline.com/common/oauth2"}
    monkeypatch.setattr(nav, "page_sur", lambda hote: None, raising=False)
    monkeypatch.setattr(nav, "_pages", lambda: [login], raising=False)
    assert nav.requete(HOTE, "GET", f"https://{HOTE}/_api/web")[0] == 0


def test_navigateur_ferme_session_perdue(nav, monkeypatch):
    """Navigateur fermé pendant l'audit : SessionPerdue (une AuthentificationRequise), jamais
    une erreur « fichier illisible »."""
    monkeypatch.setattr(nav, "ouvert", lambda: False, raising=False)
    transport = sharepoint._transport_navigateur(nav, HOTE)
    with pytest.raises(rest.SessionPerdue):
        transport("GET", f"https://{HOTE}/_api/web", {}, None, 60)
    monkeypatch.setattr(nav, "ouvert", lambda: True, raising=False)
    monkeypatch.setattr(nav, "page_sur", lambda hote: None, raising=False)
    monkeypatch.setattr(nav, "_pages", lambda: [], raising=False)
    with pytest.raises(NavigateurFerme):
        nav.requete(HOTE, "GET", f"https://{HOTE}/_api/web")


def test_requetes_simultanees_limitees(nav):
    """Des dizaines de threads : jamais plus de PARALLELES_NAVIGATEUR fetch à la fois dans l'onglet."""
    en_cours, maxi, verrou = [0], [0], threading.Lock()

    def repondre(m, p):
        with verrou:
            en_cours[0] += 1
            maxi[0] = max(maxi[0], en_cours[0])
        time.sleep(0.01)
        with verrou:
            en_cours[0] -= 1
        return reponse_ok()

    FauxWs.reponses = repondre
    fils = [threading.Thread(target=lambda: [nav.requete(HOTE, "GET", f"https://{HOTE}/_api/web")
                                             for _ in range(5)]) for _ in range(30)]
    for f in fils:
        f.start()
    for f in fils:
        f.join()
    assert maxi[0] == navmod.PARALLELES_NAVIGATEUR


def test_navigateur_lance_sans_mise_en_veille_de_l_onglet(monkeypatch, tmp_path):
    """Fenêtre réduite des heures durant : l'onglet relais ne doit être ni endormi ni ralenti."""
    lances = []

    class Processus:
        def __init__(self, arguments, **k):
            lances.append(arguments)

        def poll(self):
            return 1

    monkeypatch.setattr(navmod.subprocess, "Popen", Processus)
    n = navmod.NavigateurPilote("https://x", visible=False, profil=str(tmp_path), executable="edge.exe")
    with pytest.raises(navmod.NavigateurIndisponible):
        n._demarrer()
    arguments = " ".join(lances[0])
    for option in ("msSleepingTabs", "--disable-renderer-backgrounding", "--disable-background-timer-throttling",
                   "--disable-backgrounding-occluded-windows"):
        assert option in arguments
