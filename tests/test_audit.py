"""Audit de bout en bout sur un dossier local : statuts, La Poste, PPT partagés, ID saisis."""

from __future__ import annotations

from cep.models import ColonnesCible, StatutAudit, StatutPpt
from cep.services.acces import acces_pour
from cep.services.arborescence import lien_ouverture
from cep.services.audit import auditer_communes
from cep.services.detection import verifier_communes, verifier_ids


def auditer(source, communes, la_poste=False, **options):
    with acces_pour(source, la_poste) as acces:
        return auditer_communes(communes, source, acces, ColonnesCible(), la_poste=la_poste, **options)


def statuts(commune):
    return {l.id_imm: l.statut for l in commune.lignes}


def test_detection_exclut_deplaposte(source):
    codes = [c.code for c in acces_pour(source).lister_communes()]
    assert codes == ["04001", "05001", "2A004"]
    a_fichier = {c.code: c.a_fichier for c in acces_pour(source).lister_communes()}
    assert a_fichier == {"04001": True, "05001": False, "2A004": True}


def test_detection_la_poste(source):
    assert [c.code for c in acces_pour(source, la_poste=True).lister_communes()] == ["13001"]


def test_statuts_des_ppt(source):
    r = auditer(source, ["04001"])
    c = r.communes[0]
    assert statuts(c) == {
        "ID-04001000001A": StatutPpt.AVEC_IMAGE,       # 04001_1 : photo
        "ID-04001000002B": StatutPpt.AVEC_IMAGE,       # même PPT, lu une fois
        "ID-04001000003C": StatutPpt.VIERGE,           # 04001_2 : cadre blanc du modèle
        "ID-04001000006F": StatutPpt.SANS_ID,          # pas d'ID erreur
        "ID-04001000007G": StatutPpt.ABSENT,           # 04001_9 : seul un fichier verrou ~$ existe
    }
    assert c.nb_ppts == 3
    assert c.ids_imm_vierges == ["ID-04001000003C"]
    assert r.nb_vierges == 1 and r.nb_avec_image == 2 and r.nb_manquants == 2
    assert c.nb_lignes_lues == 7
    vierge = next(l for l in c.lignes if l.vierge)
    assert vierge.lien.endswith("cas_analyse_04001_2.pptx")
    assert vierge.ligne == 4


def test_ppt_dans_le_dossier_de_la_commune_a_defaut(source):
    c = auditer(source, ["2A004"]).communes[0]
    assert statuts(c) == {"ID-2A004000001A": StatutPpt.AVEC_IMAGE}
    assert c.dossier_ppt.endswith("2A004")


def test_commune_sans_fichier_audit(source):
    c = auditer(source, ["05001"]).communes[0]
    assert c.statut is StatutAudit.INTROUVABLE
    assert not c.lisible


def test_la_poste(source):
    r = auditer(source, ["13001"], la_poste=True)
    c = r.communes[0]
    assert c.lisible, c.message
    assert statuts(c) == {"ID-13001000001A": StatutPpt.VIERGE}
    assert "DepLAPOSTE" in c.chemin
    assert r.la_poste and "La Poste" in r.libelle_source
    # Sans l'option, 13001 n'existe pas
    assert auditer(source, ["13001"]).communes[0].statut is StatutAudit.INTROUVABLE


def test_ordre_et_arret(source):
    r = auditer(source, ["2A004", "04001"], paralleles=2)
    assert [c.commune for c in r.communes] == ["2A004", "04001"]
    assert auditer(source, ["04001"], doit_arreter=lambda: True).communes == []


def test_audit_limite_a_des_id_imm(source):
    ids = {"04001": ["ID-04001000003C", "ID-04001000004D", "ID-0400100000ZZ"]}
    r = auditer(source, ["04001"], ids=ids, type_ids="id_imm")
    c = r.communes[0]
    assert [l.id_imm for l in c.lignes] == ["ID-04001000003C"]
    assert c.ids_introuvables == ["ID-0400100000ZZ"]
    assert any("hors règle" in a and "Jessica TOHOURI" in a for a in c.avertissements)
    assert r.par_ids and r.nb_ids_demandes == 3


def test_audit_limite_a_des_id_erreur(source):
    r = auditer(source, ["04001"], ids={"04001": ["04001_1"]}, type_ids="id_erreur")
    assert [l.id_imm for l in r.communes[0].lignes] == ["ID-04001000001A", "ID-04001000002B"]


def test_verification_des_saisies(source):
    acces = acces_pour(source)
    verif = verifier_communes(["04001", "99999", " 2a004 "], acces.existe, acces.dossier)
    assert [c.code for c in verif.trouvees] == ["04001", "2A004"]
    assert verif.absentes == ["99999"]
    saisie = verifier_ids("ID-04001000003C id-2a004000001a ID-9900100000AA", acces.existe, "id_imm")
    assert saisie.groupes == {"04001": ["ID-04001000003C"], "2A004": ["ID-2A004000001A"]}
    assert list(saisie.absents) == ["99001"]
    saisie = verifier_ids("04001_2, 13002 2a004_1", acces.existe)
    assert saisie.groupes == {"04001": ["04001_2"], "2A004": ["2A004_1"]}
    assert saisie.codes_sans_id == ["13002"]


def test_lien_identique_a_bp_app():
    """Même lien que ``bpa.services.communes.build_link`` pour le dossier racine par défaut."""
    from cep.constantes import SP_BASE
    attendu = f"{SP_BASE}/Dep04/04001/analyse/cas_analyse_04001_2.pptx?web=1"
    chemin = "/sites/SwapAdresse/Documents partages/Etude Cible/audit_SNA/Dep04/04001/analyse/cas_analyse_04001_2.pptx"
    assert lien_ouverture("globaltelko.sharepoint.com", chemin) == attendu
    attendu_poste = f"{SP_BASE}/DepLAPOSTE/Dep04/04001/analyse/x.pptx?web=1"
    assert lien_ouverture("globaltelko.sharepoint.com",
                          "/sites/SwapAdresse/Documents partages/Etude Cible/audit_SNA/DepLAPOSTE/Dep04/04001/analyse/x.pptx"
                          ) == attendu_poste
