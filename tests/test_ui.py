"""Interface Tkinter pilotée : détection → audit → rapport → clic sur une ligne → exports."""

from __future__ import annotations

import sys
import threading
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
    monkeypatch.setattr("cep.chemins.JOURNAL_ERREURS", str(tmp_path / "erreurs.log"))
    monkeypatch.setattr(sys, "excepthook", sys.excepthook)          # restaurés après le test
    monkeypatch.setattr(threading, "excepthook", threading.excepthook)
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


def test_une_erreur_ne_fige_pas_l_outil(app, tmp_path):
    """Avant : une exception dans un rappel arrêtait la file, l'outil restait figé
    (bouton « occupé » à jamais). Désormais elle est consignée et l'outil continue."""
    attendre(app)
    vus = []

    def boum():
        raise RuntimeError("panne simulée")

    app.planifier(boum)
    app.planifier(lambda: vus.append("suivant"))
    app.traiter_file()
    assert vus == ["suivant"]
    assert "panne simulée" in journal(app)
    assert "panne simulée" in (tmp_path / "erreurs.log").read_text(encoding="utf-8")

    # un « fin » de traitement qui échoue libère quand même l'outil
    def fin_cassee(_):
        raise ValueError("fin cassée")

    assert app._en_fond("test", lambda: 1, fin_cassee)
    attendre(app)
    assert not app.occupe

    # exception dans un thread de travail : consignée, signalée dans le journal
    t = threading.Thread(target=boum, name="ouvrier")
    t.start(); t.join()
    app.traiter_file()
    assert "ouvrier" in (tmp_path / "erreurs.log").read_text(encoding="utf-8")


def test_case_controle_cdp_auditeur(app, tmp_path):
    attendre(app)
    app._detecter_communes()
    attendre(app)
    app.var_controle.set(True)
    app._changer_controle()
    assert app.params.controle_seul                                  # mémorisée
    app._lancer_audit()
    attendre(app)
    app.update()
    r = app.rapport
    assert r.controle_seul and (r.nb_ia, r.nb_non_ia) == (6, 2)
    assert "NON IA" in journal(app) and "6 IA BABAYAGA" in app.btn_export_csv.cget("text")
    fenetre = app.fenetre_rapport
    fenetre.withdraw()
    assert fenetre.controle and fenetre.arbre.selection() == ("04001",)
    assert fenetre.detail.heading("statut", "text") == "État de traitement"
    fenetre.var_filtre_ppt.set("👤 NON IA")
    fenetre._afficher_detail()
    assert [fenetre.detail.item(i, "values")[0] for i in fenetre.detail.get_children()] == [
        "ID-04001000004D", "ID-04001000005E"]
    fenetre._copier_commune()
    assert fenetre.clipboard_get().split("\n") == ["ID-04001000001A", "ID-04001000002B", "ID-04001000003C",
                                                   "ID-04001000006F", "ID-04001000007G"]
    csv = app._exporter("csv", chemin=str(tmp_path / "ia.csv"), ouvrir=False)
    assert "ID-04001000004D" not in open(csv, encoding="utf-8-sig").read()

    # Retour à l'audit des PPT : la fenêtre du rapport est recréée dans le bon mode.
    app.var_controle.set(False)
    app._changer_controle()
    app._lancer_audit()
    attendre(app)
    app.update()
    assert not app.rapport.controle_seul and app.rapport.nb_vierges == 1
    assert not app.fenetre_rapport.controle
    app.fenetre_rapport.destroy()


def test_session_perdue_relance_proposee_apres_reconnexion(app):
    """Session SharePoint perdue en cours d'audit : pas de relance immédiate (vouée à
    l'échec) ; elle est proposée dès la reconnexion, et fusionnée au rapport."""
    from cep.models.audit import AuditCommune, RapportAudit, StatutAudit

    attendre(app)
    app._detecter_communes()
    attendre(app)
    app._lancer_audit(["04001"])
    attendre(app)
    app.update()
    app.fenetre_rapport.withdraw()
    perdue = AuditCommune("2A004", "2A", StatutAudit.ERREUR, reseau=True,
                          message="non auditée : session SharePoint perdue (navigateur fermé) — à relancer")
    demandes = []
    app.demander_relance = lambda n: demandes.append(n) or True
    app._fin_audit(RapportAudit(communes=[perdue], colonnes=app.rapport.colonnes), fusionner=True,
                   session_perdue="navigateur fermé")
    attendre(app)
    assert demandes == [] and "reconnectez-vous" in journal(app)
    assert app._relance_apres_connexion == ["2A004"]
    app._fin_connexion(app._source())              # reconnecté
    attendre(app)
    app.update()
    assert demandes == [1] and app._relance_apres_connexion == []
    assert app.rapport.commune("2A004").lisible and not app.rapport.non_auditees_reseau
    app.fenetre_rapport.destroy()
