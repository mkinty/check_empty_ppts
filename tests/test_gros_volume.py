"""Audit complet de plusieurs milliers de communes par SharePoint, avec des incidents.

Reproduit le journal réel (audit de 3 989 communes, connexion par le navigateur) : après
≈ 3 000 communes, le navigateur relais répond « TypeError: Failed to fetch ». Avant : 3 612
communes en échec en quelques secondes. Désormais : pause, reprise, **aucune** commune en
échec, aucun PPT « illisible ».
"""

from __future__ import annotations

import os
import random
import shutil
import threading

import pytest

from cep.models import ColonnesCible
from cep.models.audit import StatutPpt
from cep.services import sharepoint_rest as rest
from cep.services.audit import SESSION_PERDUE, GardeReseau, auditer_communes
from cep.services.navigateur import RelaisInjoignable

from .test_sharepoint import FauxSharePoint, acces_api

NB_COMMUNES = 4000


def _relier(source: str, cible: str) -> None:
    try:
        os.link(source, cible)                      # rapide, sans copier les octets
    except OSError:
        shutil.copyfile(source, cible)


@pytest.fixture(scope="module")
def grand_arbre(tmp_path_factory):
    """``NB_COMMUNES`` communes (40 départements × 100), chacune copie de 04001."""
    from .conftest import ecrire_audit, ecrire_pptx, ligne, png, jpeg_photo

    modele = tmp_path_factory.mktemp("modele")
    ecrire_audit(str(modele / "audit.xlsx"), [
        ligne("ID-1", "C_1"), ligne("ID-2", "C_2"), ligne("ID-3", "C_3", cdp="Autre"),
    ])
    ecrire_pptx(str(modele / "cas_analyse_C_1.pptx"), jpeg_photo(), nom_media="image_sat.jpeg")
    ecrire_pptx(str(modele / "cas_analyse_C_2.pptx"), png())
    r = tmp_path_factory.mktemp("arbre")
    communes = []
    for d in range(1, NB_COMMUNES // 100 + 1):
        dep = f"{d:02d}"
        for i in range(1, 101):
            code = f"{dep}{i:03d}"
            analyse = r / f"Dep{dep}" / code / "analyse"
            analyse.mkdir(parents=True)
            _relier(str(modele / "audit.xlsx"), str(analyse.parent / f"audit_{code}.xlsx"))
            for nom in ("cas_analyse_C_1.pptx", "cas_analyse_C_2.pptx"):
                _relier(str(modele / nom), str(analyse / nom))
            communes.append(code)
    return str(r), communes


class Incidents:
    """Transport « par le navigateur » factice : FauxSharePoint, avec des incidents."""

    def __init__(self, serveur, pannes=(), taux_aleatoire=0.0, session_perdue_a=None, refus=None):
        self.serveur = serveur
        self.pannes = list(pannes)                    # [(début, fin)] en numéros de requête
        self.taux = taux_aleatoire
        self.session_perdue_a = session_perdue_a
        self.refus = refus                            # commune dont les fichiers sont refusés (403)
        self.n = 0
        self.echecs = 0
        self.verrou = threading.Lock()
        self.hasard = random.Random(42)

    def __call__(self, methode, url, entetes, donnees, delai):
        with self.verrou:
            self.n += 1
            n = self.n
            aleatoire = self.hasard.random() < self.taux
        if self.session_perdue_a is not None and n >= self.session_perdue_a:
            raise rest.SessionPerdue("fenêtre du navigateur fermée : reconnectez-vous")
        if aleatoire or any(a <= n < b for a, b in self.pannes):
            with self.verrou:
                self.echecs += 1
            raise RelaisInjoignable("le navigateur n'a pas pu joindre SharePoint : TypeError: Failed to fetch")
        if self.refus and f"/{self.refus}/" in url and "GetFileByServerRelativePath" in url:
            return 403, b'{"error": {"message": "Access denied"}}', {}
        return self.serveur(methode, url, entetes, donnees, delai)


def _acces(transport):
    acces = acces_api(transport.serveur)
    acces.client.transport = transport
    acces.client.attentes_s = (0, 0, 0)
    acces.client.dormir = lambda s: None
    acces.PAUSE_SESSION_S = 0
    return acces


def _auditer(arbre, transport, communes=None):
    etats = []
    with _acces(transport) as acces:
        garde = GardeReseau(acces.sonder, sonde_s=0, attente_max_s=600, on_etat=etats.append)
        r = auditer_communes(communes or arbre[1], None, acces, ColonnesCible(), paralleles=4,
                             paralleles_ppt=8, garde=garde)
    return r, garde, etats


def test_audit_complet_malgre_les_coupures(grand_arbre):
    racine, communes = grand_arbre
    transport = Incidents(FauxSharePoint(racine), taux_aleatoire=0.01,
                          pannes=[(9_000, 9_400), (15_000, 15_050)])
    r, garde, etats = _auditer(grand_arbre, transport)
    assert len(r.communes) == NB_COMMUNES
    assert not r.en_echec and not r.non_auditees_reseau
    illisibles = [l for c in r.communes for l in c.lignes if l.statut is StatutPpt.ILLISIBLE]
    assert not illisibles
    assert all(c.nb_vierges == 1 and c.nb_avec_image == 1 for c in r.communes)
    assert r.nb_vierges == NB_COMMUNES
    assert transport.echecs > 500 and garde.nb_coupures >= 2 and "retabli" in etats
    assert "abandon" not in etats


def test_session_perdue_arrete_proprement(grand_arbre):
    """Navigateur fermé en cours d'audit : les communes restantes sont « à relancer », sans
    3 000 lignes d'erreur ni une vérification de session par commune."""
    racine, communes = grand_arbre
    communes = communes[:600]
    transport = Incidents(FauxSharePoint(racine), session_perdue_a=1_500)
    r, garde, etats = _auditer(grand_arbre, transport, communes)
    assert len(r.communes) == 600
    perdues = r.non_auditees_reseau
    assert perdues and len(perdues) + sum(c.lisible for c in r.communes) == 600
    assert all(SESSION_PERDUE in c.message for c in r.communes if c.reseau)
    assert garde.session_perdue and etats.count("session") == 1
    # Après la perte, plus aucune requête au serveur pour les communes restantes.
    assert transport.n < 1_500 + 100


def test_refus_sur_une_commune_n_arrete_pas_l_audit(grand_arbre):
    """Un 403 sur un seul dossier (droits) : la session est revérifiée, elle est valide,
    seule cette commune est en échec."""
    racine, communes = grand_arbre
    communes = communes[:50]
    transport = Incidents(FauxSharePoint(racine), refus=communes[10])
    r, garde, _ = _auditer(grand_arbre, transport, communes)
    assert [c.commune for c in r.en_echec] == [communes[10]]
    assert not garde.session_perdue and not r.non_auditees_reseau
