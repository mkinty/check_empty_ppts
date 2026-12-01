"""Source SharePoint : faux serveur (API REST + en-tête Range) adossé à l'arborescence de test."""

from __future__ import annotations

import json
import os
import re
from urllib.parse import unquote

import pytest

from cep.models import API, ColonnesCible, SourceAudit, StatutPpt
from cep.services import lecture_distante, sharepoint
from cep.services.acces import AccesApi
from cep.services.analyse_ppt import analyser_ppt
from cep.services.audit import auditer_communes
from cep.services.sharepoint_rest import ClientSharePoint, TelechargementInterdit

HOTE = "globaltelko.sharepoint.com"
RACINE_SRV = "/sites/SwapAdresse/Documents partages/Etude Cible/audit_SNA"
LIEN = f"https://{HOTE}/sites/SwapAdresse/Documents%20partages/Etude%20Cible/audit_SNA"


class FauxSharePoint:
    """Répond comme l'API SharePoint, à partir d'un dossier local."""

    def __init__(self, racine_locale: str, plages: bool = True, interdit: bool = False):
        self.racine = racine_locale
        self.plages = plages
        self.interdit = interdit
        self.requetes: list[str] = []
        self.octets = 0

    def local(self, chemin_srv: str) -> str:
        assert chemin_srv.startswith(RACINE_SRV), chemin_srv
        return os.path.join(self.racine, *chemin_srv[len(RACINE_SRV):].strip("/").split("/"))

    def __call__(self, methode, url, entetes, donnees, delai):
        self.requetes.append(url)
        m = re.search(r"/_api/web/(\w+)\(decodedurl='(.*?)'\)(.*)$", url)
        ressource, chemin, suite = m.group(1), unquote(m.group(2)).replace("''", "'"), m.group(3)
        local = self.local(chemin)
        if ressource == "GetFolderByServerRelativePath":
            if suite.startswith("?$select=Exists"):
                return 200, json.dumps({"Exists": os.path.isdir(local)}).encode(), {}
            if not os.path.isdir(local):
                return 404, b'{"error": {"message": "introuvable"}}', {}
            noms = sorted(os.listdir(local))
            if suite.startswith("/Folders") and "$expand=Files" in suite:
                valeur = [{"Name": d, "Files": [{"Name": f, "TimeLastModified": "2026-11-30T10:00:00Z"}
                                                 for f in sorted(os.listdir(os.path.join(local, d)))
                                                 if os.path.isfile(os.path.join(local, d, f))]}
                          for d in noms if os.path.isdir(os.path.join(local, d))]
            elif suite.startswith("/Folders"):
                valeur = [{"Name": d} for d in noms if os.path.isdir(os.path.join(local, d))]
            else:
                valeur = [{"Name": f, "TimeLastModified": "2026-11-30T10:00:00Z",
                           "Length": os.path.getsize(os.path.join(local, f))}
                          for f in noms if os.path.isfile(os.path.join(local, f))]
            return 200, json.dumps({"value": valeur}).encode(), {}
        if ressource == "GetFileByServerRelativePath" and suite == "/$value":
            if self.interdit:
                return 403, b'{"error": {"code": "conditionalAccessPolicyEnforced", "message": "refus"}}', {}
            if not os.path.isfile(local):
                return 404, b"{}", {}
            contenu = open(local, "rb").read()
            plage = (entetes or {}).get("Range")
            if plage and self.plages:
                a, b = re.match(r"bytes=(\d*)-(\d*)", plage).groups()
                if a == "":
                    a, b = max(len(contenu) - int(b), 0), len(contenu) - 1
                else:
                    a, b = int(a), min(int(b), len(contenu) - 1)
                corps = contenu[a:b + 1]
                self.octets += len(corps)
                return 206, corps, {"content-range": f"bytes {a}-{b}/{len(contenu)}"}
            self.octets += len(contenu)
            return 200, contenu, {}
        return 400, b"{}", {}


@pytest.fixture
def serveur(racine):
    return FauxSharePoint(str(racine))


def acces_api(serveur, la_poste=False):
    client = ClientSharePoint(HOTE, {}, transport=serveur)
    return AccesApi(SourceAudit(API, LIEN, LIEN), la_poste, client=client)


def test_lien_p_r_de_bp_app_accepte():
    from cep.constantes import SP_BASE
    lien = sharepoint.analyser_lien(SP_BASE)
    assert lien.hote == HOTE and lien.chemin == RACINE_SRV
    assert sharepoint.analyser_lien(LIEN).chemin == RACINE_SRV


def test_communes_par_l_api(serveur):
    assert [c.code for c in acces_api(serveur).lister_communes()] == ["04001", "05001", "2A004"]
    assert [c.code for c in acces_api(serveur, la_poste=True).lister_communes()] == ["13001"]


def test_audit_par_l_api_identique_au_local(serveur, source):
    from cep.services.acces import acces_pour
    with acces_api(serveur) as acces:
        api = auditer_communes(["04001", "2A004", "05001"], acces.source, acces, ColonnesCible())
    with acces_pour(source) as acces:
        local = auditer_communes(["04001", "2A004", "05001"], source, acces, ColonnesCible())
    assert [[(l.id_imm, l.statut) for l in c.lignes] for c in api.communes] == \
        [[(l.id_imm, l.statut) for l in c.lignes] for c in local.communes]
    vierge = next(l for c, l in api.lignes if l.vierge)
    assert vierge.lien == (f"https://{HOTE}/:p:/r/sites/SwapAdresse/Documents%20partages/Etude%20Cible/"
                           "audit_SNA/Dep04/04001/analyse/cas_analyse_04001_2.pptx?web=1")
    assert api.communes[0].chemin.startswith(f"https://{HOTE}/")


def test_la_poste_par_l_api(serveur):
    with acces_api(serveur, la_poste=True) as acces:
        r = auditer_communes(["13001"], acces.source, acces, ColonnesCible(), la_poste=True)
    l = r.communes[0].lignes[0]
    assert l.statut is StatutPpt.VIERGE
    assert "/DepLAPOSTE/Dep13/13001/analyse/" in l.lien


def test_lecture_par_plages_economise_le_reseau(tmp_path, images):
    """Un gros PPT (2 Mo de remplissage, photo à la fin comme dans bp_app) : quelques Ko lus."""
    import zipfile
    from .conftest import ecrire_pptx
    chemin = ecrire_pptx(str(tmp_path / "gros.pptx"), None)
    with zipfile.ZipFile(chemin, "a", zipfile.ZIP_STORED) as z:
        z.writestr("ppt/media/remplissage.bin", os.urandom(2_000_000))
    # ajoute la photo et son cadre en fin d'archive, comme bp_app
    final = ecrire_pptx(str(tmp_path / "final.pptx"), images["photo"], nom_media="image_sat.jpeg")
    with zipfile.ZipFile(final) as src, zipfile.ZipFile(chemin) as gros, \
            zipfile.ZipFile(str(tmp_path / "bp.pptx"), "w", zipfile.ZIP_DEFLATED) as out:
        for n in gros.namelist():
            if n not in src.namelist():
                out.writestr(n, gros.read(n))
        for n in src.namelist():
            out.writestr(n, src.read(n))
    contenu = (tmp_path / "bp.pptx").read_bytes()
    lus = []

    def lire(plage):
        a, b = re.match(r"bytes=(\d*)-(\d*)", plage).groups()
        a, b = (len(contenu) - int(b), len(contenu) - 1) if a == "" else (int(a), min(int(b), len(contenu) - 1))
        lus.append(b - a + 1)
        return contenu[a:b + 1], {"Content-Range": f"bytes {a}-{b}/{len(contenu)}"}

    fichier = lecture_distante.ouvrir(lire, "bp.pptx")
    assert analyser_ppt(fichier).statut is StatutPpt.AVEC_IMAGE
    assert sum(lus) < 300_000 < len(contenu)


def test_serveur_sans_range(serveur, racine):
    serveur.plages = False
    with acces_api(serveur) as acces:
        r = auditer_communes(["04001"], acces.source, acces, ColonnesCible())
    assert r.nb_vierges == 1 and r.nb_avec_image == 2


def test_telechargement_interdit(serveur):
    serveur.interdit = True
    with acces_api(serveur) as acces:
        r = auditer_communes(["04001", "2A004"], acces.source, acces, ColonnesCible(), paralleles=1)
    assert all("téléchargement interdit" in c.message for c in r.communes)
    assert isinstance(TelechargementInterdit("x"), PermissionError)
