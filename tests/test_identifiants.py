"""ID imm : formats « ID-<insee>… » et « IMB/<insee>/<…>/<…> » (identifiant ARCEP)."""

from __future__ import annotations

from cep.models import ColonnesCible, LOCAL, SourceAudit, StatutPpt
from cep.services.acces import acces_pour
from cep.services.audit import auditer_communes
from cep.services.detection import grouper, verifier_ids
from cep.services.identifiants import (
    codes_sans_id, extraire_ids_imm, ids_imm_non_reconnus, insee_de_id_imm,
)

from .conftest import ecrire_audit, ecrire_pptx, ligne


def test_insee_des_deux_formats():
    assert insee_de_id_imm("ID-58006000005V") == "58006"
    assert insee_de_id_imm("ID-2B030000006D") == "2B030"
    assert insee_de_id_imm("IMB/04112/X/04L6") == "04112"
    assert insee_de_id_imm("imb/2a004/C/0A8M") == "2A004"
    assert insee_de_id_imm(" IMB / 06027 / X / 0870 ") == "06027"
    assert insee_de_id_imm("SC-BAT-00LYL") == ""
    assert insee_de_id_imm("IMB/0411/X/04L6") == ""          # INSEE à 4 chiffres : invalide


def test_extraction_texte_libre_melange():
    texte = ("IMB/04112/X/04L6, ID-58006000005V;imb/06027/x/09vr\n"
             "IMB / 06027 / X / 07N4 | SC-BAT-00LYL  IMB/04112/X/04L6")
    assert extraire_ids_imm(texte) == ["IMB/04112/X/04L6", "ID-58006000005V", "IMB/06027/X/09VR",
                                       "IMB/06027/X/07N4"]
    assert ids_imm_non_reconnus(texte) == ["SC-BAT-00LYL"]
    assert ids_imm_non_reconnus("ID imm\nIMB/04112/X/04L6") == []     # en-tête : pas un ID


def test_groupement_par_commune():
    assert grouper("IMB/04112/X/04L6 ID-04112000001A IMB/2A004/X/0001", "id_imm") == {
        "04112": ["IMB/04112/X/04L6", "ID-04112000001A"], "2A004": ["IMB/2A004/X/0001"]}


def test_un_imb_colle_dans_les_id_erreur_n_est_pas_un_code_insee_seul():
    assert codes_sans_id("IMB/04112/X/04L6 13001_2 05001") == ["05001"]


def test_audit_limite_a_des_imb(tmp_path, images):
    racine = tmp_path / "r"
    c = racine / "Dep04" / "04112"
    ecrire_audit(str(c / "audit_04112.xlsx"), [
        ligne("IMB/04112/X/04L6", "04112_1"),
        ligne("IMB/04112/X/09VR", "04112_2"),
        ligne("ID-04112000003C", "04112_2"),
    ])
    ecrire_pptx(str(c / "analyse" / "cas_analyse_04112_1.pptx"), images["blanc"])
    ecrire_pptx(str(c / "analyse" / "cas_analyse_04112_2.pptx"), images["photo"], nom_media="p.jpeg")
    source = SourceAudit(LOCAL, str(racine))
    with acces_pour(source) as acces:
        saisie = verifier_ids("imb/04112/x/04l6  IMB/04112/X/09VR SC-BAT-00LYL", acces.existe, "id_imm")
        assert saisie.groupes == {"04112": ["IMB/04112/X/04L6", "IMB/04112/X/09VR"]}
        assert saisie.non_reconnus == ["SC-BAT-00LYL"]
        r = auditer_communes(["04112"], source, acces, ColonnesCible(), ids=saisie.groupes, type_ids="id_imm")
    lignes = {l.id_imm: l.statut for l in r.communes[0].lignes}
    assert lignes == {"IMB/04112/X/04L6": StatutPpt.VIERGE, "IMB/04112/X/09VR": StatutPpt.AVEC_IMAGE}
    assert r.ids_imm_vierges == ["IMB/04112/X/04L6"]


def test_id_imm_d_une_commune_voisine_signale(source):
    with acces_pour(source) as acces:
        r = auditer_communes(["04001"], source, acces, ColonnesCible(),
                             ids={"04001": ["ID-04166000001L"]}, type_ids="id_imm")
    assert "commune voisine" in r.communes[0].avertissements[0]
