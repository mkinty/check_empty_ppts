"""Lecture de l'onglet « Audit » : règle de ciblage, en-têtes en double, colonnes absentes."""

from __future__ import annotations

import pytest

from cep.models import ColonnesCible
from cep.services import lecture_excel
from cep.services.lecture_excel import ColonneAbsente, OngletIntrouvable, lire_fichier, resoudre

from .conftest import ecrire_audit, ligne


def test_regle_de_ciblage_casse_comprise():
    c = ColonnesCible()
    assert c.est_ciblee("IA BABAYAGA", "IA BABAYAGA")
    assert c.est_ciblee("  IA BABAYAGA ", "IA BABAYAGA")            # espaces de bord invisibles
    assert not c.est_ciblee("IA Babayaga", "IA BABAYAGA")
    assert not c.est_ciblee("IA BABAYAGA", "ia babayaga")
    assert not c.est_ciblee("IA BABAYAGA", "")
    assert not c.est_ciblee("Jessica TOHOURI", "IA BABAYAGA")
    assert not ColonnesCible(valeur_cible="  ").est_ciblee("", "")


def test_resoudre_premiere_correspondance_exacte():
    entetes = {9: "Auditeur", 33: "Audit", 49: "Audit", 50: "auditeur"}
    assert resoudre("Auditeur", entetes) == 9                  # et non la dernière (comme le moteur sna)
    assert resoudre("auditeur", entetes) == 50                 # libellé identique d'abord
    assert resoudre("AUDITEUR", entetes) == 9                  # sinon : première, casse ignorée
    assert resoudre("Audit", entetes) == 33
    assert resoudre("AI", entetes) == 35                       # lettre de colonne
    assert resoudre("CDP", entetes) is None                    # 3 lettres : jamais prise pour une lettre


def test_lignes_ciblees_et_doublon_auditeur(source):
    lecture = lire_fichier(f"{source.racine}/Dep04/04001/audit_04001.xlsx", ColonnesCible())
    ciblees = lecture.ciblees(ColonnesCible())
    assert [l.id_imm for l in ciblees] == ["ID-04001000001A", "ID-04001000002B", "ID-04001000003C",
                                           "ID-04001000006F", "ID-04001000007G"]
    # « Auditeur » (I) = IA BABAYAGA, « auditeur » (L) = AUTRE : c'est la première qui compte.
    assert lecture.colonnes["auditeur"] == "Auditeur (J)"
    assert lecture.nb_lignes_lues == 7
    assert len(lecture.lignes) == 7


def test_valeurs_completes_pour_export(source):
    lecture = lire_fichier(f"{source.racine}/Dep04/04001/audit_04001.xlsx", ColonnesCible())
    assert lecture.entetes[-2:] == ["Audit (L)", "auditeur (M)"]     # doublons repérés par leur lettre
    premiere = lecture.ciblees(ColonnesCible())[0]
    valeurs = dict(zip(lecture.entetes, premiere.valeurs))
    assert valeurs["ID imm"] == "ID-04001000001A"
    assert valeurs["Date audit"] == "09/12/2025"                # numéro de série 46000 → date
    assert ciblees_analyse(lecture) == {"ID-04001000003C": "IPE et SNA NOK"}


def ciblees_analyse(lecture):
    return {l.id_imm: l.analyse_log for l in lecture.ciblees(ColonnesCible()) if l.analyse_log}


def test_colonne_analyse_facultative(tmp_path):
    chemin = ecrire_audit(str(tmp_path / "a.xlsx"), [ligne("ID-04001000001A", "04001_1")],
                          entetes=["ID imm", "ID erreur", "CDP", "Auditeur"])
    assert lire_fichier(chemin, ColonnesCible()).ciblees(ColonnesCible())[0].analyse_log == ""


def test_repli_openpyxl_meme_resultat(source, monkeypatch):
    chemin = f"{source.racine}/Dep04/04001/audit_04001.xlsx"
    rapide = lire_fichier(chemin, ColonnesCible())

    def refuser(*a, **k):
        raise lecture_excel.LectureImpossible("forcé")
    monkeypatch.setattr(lecture_excel, "_toutes_cellules_rapide", refuser)
    lent = lire_fichier(chemin, ColonnesCible())
    assert lent.mode == "openpyxl"
    assert [(l.ligne, l.id_imm, l.cdp, l.auditeur) for l in lent.lignes] == \
        [(l.ligne, l.id_imm, l.cdp, l.auditeur) for l in rapide.lignes]
    assert lent.valeurs == rapide.valeurs


def test_colonne_absente(tmp_path):
    chemin = ecrire_audit(str(tmp_path / "a.xlsx"), [ligne("ID-04001000001A", "04001_1")],
                          entetes=["ID imm", "ID erreur", "Auditeur"])
    with pytest.raises(ColonneAbsente, match="CDP"):
        lire_fichier(chemin, ColonnesCible())


def test_onglet_absent(tmp_path):
    chemin = ecrire_audit(str(tmp_path / "a.xlsx"), [], onglet="Feuil1")
    with pytest.raises(OngletIntrouvable):
        lire_fichier(chemin, ColonnesCible())


def test_colonnes_personnalisees(tmp_path):
    chemin = ecrire_audit(str(tmp_path / "a.xlsx"), [{"Imm": "ID-1", "Err": "04001_1", "Chef": "X", "Aud": "X"}],
                          entetes=["Imm", "Err", "Chef", "Aud"])
    colonnes = ColonnesCible(id_imm="Imm", id_erreur="Err", cdp="Chef", auditeur="Aud", valeur_cible="X")
    assert [l.id_erreur for l in lire_fichier(chemin, colonnes).ciblees(colonnes)] == ["04001_1"]
