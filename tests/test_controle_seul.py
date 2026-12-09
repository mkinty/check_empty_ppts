"""Contrôle CDP / Auditeur seul : état de traitement « IA BABAYAGA » / « NON IA », aucun PPT lu."""

from __future__ import annotations

import csv
import io

from openpyxl import load_workbook

from cep.config import Parametres
from cep.models import ColonnesCible, StatutAudit
from cep.services import acces as acces_mod
from cep.services.acces import acces_pour
from cep.services.audit import auditer_communes
from cep.services.export import exporter, nom_fichier_defaut
from cep.views import presentation as p
from cep.views.rapport_tableur import ENTETES_CONTROLE


def controler(source, communes, la_poste=False, **options):
    with acces_pour(source, la_poste) as acces:
        return auditer_communes(communes, source, acces, ColonnesCible(), la_poste=la_poste,
                                controle_seul=True, **options)


def test_etat_de_traitement_casse_comprise(source):
    r = controler(source, ["04001"])
    c = r.communes[0]
    assert r.controle_seul and c.controle_seul
    etats = {l.id_imm: l.etat_traitement for l in c.lignes}
    assert etats == {
        "ID-04001000001A": "IA BABAYAGA",
        "ID-04001000002B": "IA BABAYAGA",
        "ID-04001000003C": "IA BABAYAGA",
        "ID-04001000004D": "NON IA",          # CDP « Jessica TOHOURI »
        "ID-04001000005E": "NON IA",          # Auditeur « IA Babayaga » : la casse compte
        "ID-04001000006F": "IA BABAYAGA",     # sans ID erreur : sans importance ici
        "ID-04001000007G": "IA BABAYAGA",     # « auditeur » (colonne L) ignorée : c'est « Auditeur » qui compte
    }
    assert (c.nb_ia, c.nb_non_ia) == (5, 2)
    non_ia = {l.id_imm: l.detail for l in c.lignes if not l.ia}
    assert non_ia["ID-04001000004D"] == "CDP « Jessica TOHOURI »"
    assert non_ia["ID-04001000005E"] == "Auditeur « IA Babayaga »"
    assert c.dossier_ppt == "" and all(not l.lien for l in c.lignes)


def test_aucun_ppt_lu(source, monkeypatch):
    def interdit(*a, **k):
        raise AssertionError("aucun PPT ne doit être listé ni lu en contrôle seul")
    monkeypatch.setattr(acces_mod.AccesFichiers, "ppts", interdit)
    monkeypatch.setattr(acces_mod.AccesFichiers, "ouvrir_ppt", interdit)
    r = controler(source, ["04001", "2A004", "05001"])
    assert [c.statut for c in r.communes] == [StatutAudit.OK, StatutAudit.OK, StatutAudit.INTROUVABLE]
    assert (r.nb_ia, r.nb_non_ia) == (6, 2)
    assert p.etat(r.communes[0]) is p.ETAT_AVEC_IA
    assert "6 « IA BABAYAGA »" in " ".join(p.resume(r))


def test_restreint_aux_id_imm_saisis(source):
    r = controler(source, ["04001"], ids={"04001": ["ID-04001000004D", "ID-04001000001A"]}, type_ids="id_imm")
    c = r.communes[0]
    assert sorted((l.id_imm, l.etat_traitement) for l in c.lignes) == [
        ("ID-04001000001A", "IA BABAYAGA"), ("ID-04001000004D", "NON IA")]


def test_exports_lignes_ia_toutes_colonnes(source, tmp_path):
    r = controler(source, ["04001", "2A004"])
    assert nom_fichier_defaut(r, "csv").startswith("controle_ia_")
    chemin = exporter(r, str(tmp_path / "ia.csv"), "csv")
    lignes = list(csv.reader(io.StringIO(open(chemin, encoding="utf-8-sig").read()), delimiter=";"))
    entetes, corps = lignes[0], lignes[1:]
    assert entetes[:len(ENTETES_CONTROLE)] == ENTETES_CONTROLE
    assert "Adresse" in entetes and "Validation finale" in entetes        # toutes les colonnes du fichier
    assert len(corps) == 6 and {l[8] for l in corps} == {"IA BABAYAGA"}
    assert "ID-04001000004D" not in {l[2] for l in corps}

    classeur = load_workbook(exporter(r, str(tmp_path / "ia.xlsx"), "xlsx"))
    assert classeur.sheetnames == ["Synthèse", "IA BABAYAGA", "Toutes les lignes", "Communes"]
    assert classeur["IA BABAYAGA"].max_row == 7
    toutes = classeur["Toutes les lignes"]
    assert toutes.max_row == 9
    assert {toutes.cell(i, 9).value for i in range(2, 10)} == {"IA BABAYAGA", "NON IA"}


def test_configuration_memorise_la_case():
    assert Parametres.from_dict(Parametres(controle_seul=True).to_dict()).controle_seul
    assert not Parametres.from_dict({}).controle_seul
