"""Interface Tkinter pilotée : détection → audit → rapport → clic sur une ligne → exports."""

from __future__ import annotations

import time
import tkinter as tk

import pytest

from cep.config import Parametres, enregistrer
from cep.ui.application import Application


@pytest.fixture
def app(tmp_path, racine, monkeypatch):
    fichier = str(tmp_path / "config.json")
    enregistrer(Parametres(source="local", racine=str(racine)), fichier)
    monkeypatch.setattr("tkinter.messagebox.showinfo", lambda *a, **k: None)
    monkeypatch.setattr("tkinter.messagebox.showwarning", lambda *a, **k: None)
    try:
        application = Application(fichier_config=fichier)
    except tk.TclError as exc:  # pragma: no cover — pas d'affichage
        pytest.skip(f"Tk indisponible : {exc}")
    application.withdraw()
    yield application
    application.destroy()


def attendre(app, limite_s: float = 30) -> None:
    fin = time.monotonic() + limite_s
    while True:
        app.update()
        app.traiter_file()
        if not app.occupe:
            return
        assert time.monotonic() < fin, "traitement trop long"
        time.sleep(0.02)


def journal(app) -> str:
    return app.txt_log.get("1.0", "end")


def test_parcours_complet(app, tmp_path, monkeypatch):
    attendre(app)
    app._detecter_communes()
    attendre(app)
    assert app.liste_com.codes == ["04001", "05001", "2A004"]
    assert app._communes_choisies() == ["04001", "2A004"]          # 05001 sans fichier audit
    assert "3 commune(s) détectée(s)" in journal(app)

    app._lancer_audit()
    attendre(app)
    app.update()
    assert app.rapport is not None and app.rapport.nb_vierges == 1
    assert "1 sans image (vierge)" in journal(app)
    fenetre = app.fenetre_rapport
    assert fenetre is not None and fenetre.winfo_exists()
    fenetre.withdraw()

    # La commune avec un PPT vierge est présélectionnée ; le tableau montre ses lignes ciblées.
    assert fenetre.arbre.selection() == ("04001",)
    lignes = [fenetre.detail.item(i, "values") for i in fenetre.detail.get_children()]
    assert [v[0] for v in lignes] == ["ID-04001000001A", "ID-04001000002B", "ID-04001000003C",
                                      "ID-04001000006F", "ID-04001000007G"]
    assert fenetre.detail["columns"][2:5] == ("ligne", "analyse", "cdp")      # entre Ligne et CDP
    assert lignes[2][1:6] == ("04001_2", "4", "IPE et SNA NOK", "IA BABAYAGA", "IA BABAYAGA")
    assert "vierge" in lignes[2][6]

    # Clic sur une ligne → ouverture du PPT (une seule fois malgré un double-clic).
    ouverts = []
    fenetre.ouvrir = lambda lien: ouverts.append(lien) or True
    iid = fenetre.detail.get_children()[2]
    assert fenetre.ouvrir_ligne(iid)
    assert not fenetre.ouvrir_ligne(iid)                            # anti-rebond
    assert ouverts and ouverts[0].endswith("cas_analyse_04001_2.pptx")
    assert not fenetre.ouvrir_ligne(fenetre.detail.get_children()[4])   # PPT introuvable : rien à ouvrir

    # Filtre « Vierges » du détail.
    fenetre.var_filtre_ppt.set("⬜ Vierges")
    fenetre._afficher_detail()
    assert len(fenetre.detail.get_children()) == 1

    # Copie des ID imm vierges.
    fenetre._copier_commune()
    assert fenetre.clipboard_get() == "ID-04001000003C"

    # Exports (sans boîte de dialogue).
    csv = app._exporter("csv", chemin=str(tmp_path / "v.csv"), ouvrir=False)
    xlsx = app._exporter("xlsx", chemin=str(tmp_path / "v.xlsx"), ouvrir=False)
    assert csv and xlsx
    assert "ID-04001000003C" in open(csv, encoding="utf-8-sig").read()


def test_case_la_poste(app):
    attendre(app)
    app.var_la_poste.set(True)
    app._changer_la_poste()
    assert "DepLAPOSTE" in app.lbl_arbo.cget("text")
    app._detecter_communes()
    attendre(app)
    assert app.liste_com.codes == ["13001"]
    app._lancer_audit()
    attendre(app)
    app.update()
    assert app.rapport.la_poste and app.rapport.nb_vierges == 1
    assert app.params.la_poste                                     # mémorisé
    app.fenetre_rapport.destroy()


def test_relance_des_communes_non_auditees(app):
    """Fin d'audit avec des communes non auditées (réseau) : relance proposée, fusionnée au rapport."""
    from cep.models.audit import AuditCommune, RapportAudit, StatutAudit

    attendre(app)
    app._detecter_communes()
    attendre(app)
    app._lancer_audit(["04001"])
    attendre(app)
    app.update()
    app.fenetre_rapport.withdraw()
    coupee = AuditCommune("2A004", "2A", StatutAudit.ERREUR, message="non auditée — à relancer", reseau=True)
    partiel = RapportAudit(communes=[coupee], colonnes=app.rapport.colonnes)
    demandes = []
    app.demander_relance = lambda n: demandes.append(n) or True
    app._fin_audit(partiel, fusionner=True)
    attendre(app)
    app.update()
    assert demandes == [1] and "non auditée(s) faute de réseau" in journal(app)
    assert [c.commune for c in app.rapport.communes] == ["04001", "2A004"]
    assert not app.rapport.non_auditees_reseau and app.rapport.commune("2A004").lisible
    app.fenetre_rapport.destroy()
