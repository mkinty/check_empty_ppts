"""Exports Excel / CSV et persistance de la configuration."""

from __future__ import annotations

import csv
import io

from openpyxl import load_workbook

from cep.config import Parametres, charger, enregistrer
from cep.constantes import SP_BASE, est_dossier_departement
from cep.models import ColonnesCible
from cep.services.acces import acces_pour
from cep.services.audit import auditer_communes
from cep.services.export import exporter, nom_fichier_defaut
from cep.views.rapport_tableur import ENTETES_FIXES


def rapport(source, communes=("04001", "2A004", "05001")):
    with acces_pour(source) as acces:
        return auditer_communes(list(communes), source, acces, ColonnesCible())


def test_csv_ppt_vierges_toutes_colonnes(source, tmp_path):
    chemin = exporter(rapport(source), str(tmp_path / "v.csv"), "csv")
    brut = open(chemin, "rb").read()
    assert brut.startswith(b"\xef\xbb\xbf")                       # BOM : Excel lit les accents
    lignes = list(csv.reader(io.StringIO(brut.decode("utf-8-sig")), delimiter=";"))
    entetes = lignes[0]
    assert entetes[:len(ENTETES_FIXES)] == ENTETES_FIXES
    assert entetes[len(ENTETES_FIXES):] == ["Date Analyse", "ID imm", "INSEE", "Adresse", "Analyse nombre de Logement", "ID erreur", "CDP",
                                            "Audit", "Date audit", "Auditeur", "Validation finale",
                                            "Audit (L)", "auditeur (M)"]
    assert len(lignes) == 2                                      # une seule ligne à PPT vierge
    valeurs = dict(zip(entetes[len(ENTETES_FIXES):], lignes[1][len(ENTETES_FIXES):]))
    assert lignes[1][:5] == ["Dep04", "04001", "ID-04001000003C", "04001_2", "4"]
    assert lignes[1][5] == "IPE et SNA NOK"
    assert lignes[1][8] == "Sans image (vierge)"
    assert valeurs["Adresse"] == "1 RUE X"


def test_xlsx_quatre_onglets(source, tmp_path):
    r = rapport(source)
    chemin = exporter(r, str(tmp_path / nom_fichier_defaut(r, "xlsx")), "xlsx")
    classeur = load_workbook(chemin)
    assert classeur.sheetnames == ["Synthèse", "PPT vierges", "Lignes auditées", "Communes"]
    vierges = classeur["PPT vierges"]
    assert vierges.max_row == 2 and vierges.cell(2, 3).value == "ID-04001000003C"
    assert classeur["Lignes auditées"].max_row == 1 + r.nb_lignes
    assert classeur["Lignes auditées"].max_column == len(ENTETES_FIXES)
    assert classeur["Communes"].max_row == 4
    assert vierges.freeze_panes == "A2" and vierges.auto_filter.ref


def test_nom_fichier(source):
    r = rapport(source, ["04001"])
    assert nom_fichier_defaut(r, "csv").startswith("ppts_vierges_") and nom_fichier_defaut(r).endswith(".xlsx")
    r.la_poste = True
    assert "_laposte_" in nom_fichier_defaut(r)


def test_configuration_aller_retour(tmp_path):
    fichier = str(tmp_path / "c.json")
    assert charger(fichier).lien_sharepoint == SP_BASE          # défaut : dossier racine de bp_app
    p = Parametres(source="local", racine="C:/x", la_poste=True, communes=["04001"], ids_cibles=["04001_1"],
                   colonnes=ColonnesCible(valeur_cible="IA BABAYAGA", dossier_ppt=""), paralleles=99)
    assert enregistrer(p, fichier)
    relu = charger(fichier)
    assert relu.la_poste and relu.source == "local" and relu.communes == ["04001"]
    assert relu.colonnes.dossier_ppt == "" and relu.paralleles == 16


def test_configuration_corrompue(tmp_path):
    fichier = tmp_path / "c.json"
    fichier.write_text("{pas du json", encoding="utf-8")
    assert charger(str(fichier)) == Parametres()


def test_dossiers_departement():
    assert est_dossier_departement("Dep13") and est_dossier_departement("dep2A") and est_dossier_departement("Dep97")
    assert not est_dossier_departement("DepLAPOSTE") and not est_dossier_departement("Dep1")


def test_configuration_fichier_tenu_un_instant(tmp_path, monkeypatch):
    """Antivirus / OneDrive tiennent le fichier un instant : « Configuration non enregistrée »
    s'affichait. Désormais l'enregistrement est réessayé."""
    import os
    import cep.config as config

    monkeypatch.setattr(config, "PAUSE_ENREGISTREMENT_S", 0)
    fichier = str(tmp_path / "config.json")
    vrai_replace, refus = os.replace, [2]

    def replace(a, b):
        if refus[0]:
            refus[0] -= 1
            raise PermissionError(32, "fichier utilisé par un autre processus")
        return vrai_replace(a, b)

    monkeypatch.setattr(config.os, "replace", replace)
    p = Parametres()
    p.communes = ["04001"]
    assert enregistrer(p, fichier)
    assert charger(fichier).communes == ["04001"]
    assert not [f for f in os.listdir(tmp_path) if f.endswith(".tmp")]     # rien ne traîne


def test_configuration_remplacement_impossible_ecriture_directe(tmp_path, monkeypatch):
    import cep.config as config

    monkeypatch.setattr(config, "PAUSE_ENREGISTREMENT_S", 0)
    monkeypatch.setattr(config.os, "replace", lambda a, b: (_ for _ in ()).throw(PermissionError(5, "refus")))
    fichier = str(tmp_path / "config.json")
    p = Parametres()
    p.communes = ["2A004"]
    assert enregistrer(p, fichier)
    assert charger(fichier).communes == ["2A004"]
