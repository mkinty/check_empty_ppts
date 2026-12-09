"""Fenêtre principale de l'outil (Tkinter) — même déroulé qu'audit_validation_finale.

    1. dossier racine : dossier local (parcourir), ou lien SharePoint du dossier
       racine (connexion par le navigateur) — et case « 📮 Communes La Poste »
       (arborescence ``<racine>/DepLAPOSTE/Dep<XX>/…``) ;
    2. communes — toutes celles détectées, codes INSEE renseignés, ou seulement
       des ID erreur / ID imm collés ;
    3. audit : lignes « CDP = Auditeur = IA BABAYAGA », puis leur PPT (threads
       de fond, journal en temps réel), rapport en popup, export Excel / CSV.

Toute la logique métier est dans ``cep.services``. Les threads de fond ne touchent
jamais aux widgets : ils déposent leurs messages et rappels dans une file vidée
périodiquement sur le thread principal.
"""

from __future__ import annotations

from collections.abc import Callable
import os
import queue
import threading
import tkinter as tk
import traceback
from tkinter import filedialog, messagebox, ttk

from .. import chemins, erreurs
from ..config import Parametres, charger, enregistrer
from ..constantes import DEP_LAPOSTE
from ..models.audit import PAR_ID_ERREUR, PAR_ID_IMM, AuditCommune, RapportAudit
from ..models.source import LOCAL, SourceAudit
from ..services import detection, sharepoint, sharepoint_rest
from ..services.acces import acces_pour
from ..services.audit import ATTENTE_MAX_S, SONDE_S, TELECHARGEMENT_INTERDIT, GardeReseau, auditer_communes
from ..services.export import FORMATS, exporter, nom_fichier_defaut, ouvrir_fichier
from ..services.import_liste import COLONNES_ID, COLONNES_ID_IMM, COLONNES_INSEE
from ..views import presentation as p
from .composants import (
    DialogueColonnes, DialogueSaisie, ZoneDefilante, bouton, carte, case, champ, configurer_styles,
)
from .fenetre_rapport import FenetreRapport
from .theme import Couleurs, Polices

SEPARATEUR = "─" * 64
PERIODE_FILE = 100  # ms


class Application(tk.Tk):
    def __init__(self, fichier_config: str = chemins.CONFIG_FILE):
        super().__init__()
        self.fichier_config = fichier_config
        self.params: Parametres = charger(fichier_config)
        self.rapport: RapportAudit | None = None
        self.fenetre_rapport: FenetreRapport | None = None
        self.occupe = False
        self._arret = threading.Event()
        self._relance_apres_connexion: list[str] = []   # communes à relancer une fois reconnecté
        self._file: queue.Queue[Callable[[], None]] = queue.Queue()

        self.title("Audit des PPT (avec / sans image) — Projet SNA")
        hauteur = min(900, max(self.winfo_screenheight() - 90, 480))
        self.geometry(f"1100x{hauteur}")
        self.minsize(760, 420)
        self.configure(bg=Couleurs.FOND)
        configurer_styles(self)

        self.var_racine = tk.StringVar(value=self.params.racine)
        self.var_source = tk.StringVar(value=self.params.source)
        self.var_lien = tk.StringVar(value=self.params.lien_sharepoint)
        self.var_la_poste = tk.BooleanVar(value=self.params.la_poste)
        self.var_controle = tk.BooleanVar(value=self.params.controle_seul)
        self._source_sp: SourceAudit | None = None
        self.ids_cibles: dict[str, list[str]] = {}
        self.type_cibles = self.params.type_ids

        self._construire()
        self._restaurer_selection()
        self._maj_etat()
        erreurs.installer(lambda resume: self.journaliser(
            f"❌ Erreur imprévue (détails dans {chemins.JOURNAL_ERREURS}) : {resume}", Couleurs.ERREUR))
        self.after(PERIODE_FILE, self._vider_file)
        if self.var_source.get() == "sharepoint" and self.var_lien.get().strip():
            self.after(300, lambda: self._connecter_sharepoint(silencieux=True))

    # ══ Construction ══════════════════════════════════════════════
    def _construire(self) -> None:
        entete = tk.Frame(self, bg=Couleurs.FOND_HEADER, pady=10)
        entete.pack(fill="x")
        tk.Label(entete, text="  🖼️  Audit des PPT — avec ou sans image", font=Polices.TITRE,
                 bg=Couleurs.FOND_HEADER, fg=Couleurs.TEXTE).pack(side="left")
        self.lbl_arbo = tk.Label(entete, text="", font=Polices.MONO, bg=Couleurs.FOND_HEADER,
                                 fg=Couleurs.TEXTE_SECONDAIRE)
        self.lbl_arbo.pack(side="right")

        self.zone = ZoneDefilante(self, bg=Couleurs.FOND)
        self.zone.pack(fill="both", expand=True)
        corps = tk.Frame(self.zone.interieur, bg=Couleurs.FOND)
        corps.pack(fill="both", expand=True, padx=16, pady=10)

        self._construire_racine(corps)
        self._construire_communes(corps)
        self._construire_audit(corps)
        self._construire_journal(corps)
        self._maj_arbo()

    def _construire_racine(self, parent) -> None:
        c = carte(parent, "1 · Dossier racine")
        c.pack(fill="x")
        choix = tk.Frame(c.interieur, bg=Couleurs.FOND_CARTE)
        choix.pack(fill="x", pady=(0, 6))
        self.choix_source = {}
        for valeur, texte in (("local", "📁 Dossier local (parcourir)"),
                              ("sharepoint", "🌐 Lien SharePoint (version serveur)")):
            radio = tk.Radiobutton(
                choix, text=texte, value=valeur, variable=self.var_source, command=self._changer_source,
                bg=Couleurs.FOND_CARTE, fg=Couleurs.TEXTE, selectcolor=Couleurs.FOND_PANNEAU2,
                activebackground=Couleurs.FOND_CARTE, activeforeground=Couleurs.TEXTE,
                font=Polices.LABEL, cursor="hand2",
            )
            radio.pack(side="left", padx=(0, 22))
            self.choix_source[valeur] = radio
        self.case_la_poste = case(choix, f"  📮 Communes La Poste (sous-dossier {DEP_LAPOSTE})", self.var_la_poste,
                                  Couleurs.AMBRE, command=self._changer_la_poste)
        self.case_la_poste.pack(side="right")

        self.ligne_local = tk.Frame(c.interieur, bg=Couleurs.FOND_CARTE)
        champ(self.ligne_local, self.var_racine).pack(side="left", fill="x", expand=True)
        bouton(self.ligne_local, "📁 Parcourir", self._parcourir_racine).pack(side="left", padx=(6, 0))
        bouton(self.ligne_local, "Enregistrer", self._enregistrer_racine, "succes").pack(side="left", padx=(6, 0))

        self.ligne_sp = tk.Frame(c.interieur, bg=Couleurs.FOND_CARTE)
        self.champ_lien = champ(self.ligne_sp, self.var_lien)
        self.champ_lien.pack(side="left", fill="x", expand=True)
        self.champ_lien.bind("<Return>", lambda e: self._connecter_sharepoint())
        self.btn_connecter = bouton(self.ligne_sp, "🔗 Se connecter", self._connecter_sharepoint, "succes")
        self.btn_connecter.pack(side="left", padx=(6, 0))
        self.btn_oublier = bouton(self.ligne_sp, "🚪 Oublier", self._oublier_connexion, "discret")
        self.btn_oublier.pack(side="left", padx=(6, 0))

        self.lbl_source = tk.Label(c.interieur, text="", bg=Couleurs.FOND_CARTE, fg=Couleurs.TEXTE_SECONDAIRE,
                                   font=Polices.PETIT, anchor="w", justify="left")
        self.lbl_source.pack(fill="x", pady=(4, 0), side="bottom")
        self._changer_source(initial=True)

    def _construire_communes(self, parent) -> None:
        self.carte_communes = carte(parent, "2 · Communes", "codes INSEE — <racine>/Dep<XX>/<commune>")
        c = self.carte_communes
        c.pack(fill="both", pady=(8, 0))
        boutons = tk.Frame(c.interieur, bg=Couleurs.FOND_CARTE)
        boutons.pack(fill="x")
        self.btn_det_com = bouton(boutons, "🔍 Détecter toutes les communes", self._detecter_communes, "principal")
        self.btn_det_com.pack(side="left")
        self.btn_saisie_com = bouton(boutons, "✏️ Renseigner…", self._renseigner_communes)
        self.btn_saisie_com.pack(side="left", padx=6)
        self.btn_saisie_ids = bouton(boutons, "🎯 ID erreur…", self._renseigner_ids)
        self.btn_saisie_ids.pack(side="left")
        self.btn_saisie_imm = bouton(boutons, "🆔 ID imm…", lambda: self._renseigner_ids(PAR_ID_IMM))
        self.btn_saisie_imm.pack(side="left", padx=6)
        self.cadre_perimetre = tk.Frame(c.interieur, bg=Couleurs.FOND_CARTE)
        self.lbl_perimetre = tk.Label(self.cadre_perimetre, text="", bg=Couleurs.FOND_CARTE, fg=Couleurs.INFO,
                                      font=Polices.PETIT, anchor="w", justify="left", wraplength=820)
        self.lbl_perimetre.pack(side="left", fill="x", expand=True)
        self.btn_effacer_ids = bouton(self.cadre_perimetre, "✖ Communes entières", self._effacer_ids, "discret")
        self.btn_effacer_ids.pack(side="right")
        self.liste_com = self._liste(c.interieur)
        self.liste_com.bind("<<ListboxSelect>>", lambda e: (self._sauver_selection(), self._maj_etat()))
        self.lbl_com = self._ligne_selection(c.interieur, self.liste_com)
        ligne = self.lbl_com.master
        self.btn_vider_ids = bouton(ligne, "🗑 ID saisis", self._vider_ids, "discret", padx=8, pady=2)
        self.btn_vider_ids.pack(side="right", padx=(0, 12))
        self.btn_vider_com = bouton(ligne, "🗑 Communes", self._vider_communes, "discret", padx=8, pady=2)
        self.btn_vider_com.pack(side="right", padx=4)

    def _liste(self, parent) -> tk.Listbox:
        cadre = tk.Frame(parent, bg=Couleurs.FOND_CARTE)
        cadre.pack(fill="both", expand=True, pady=(8, 4))
        liste = tk.Listbox(
            cadre, selectmode="extended", height=6, bg=Couleurs.FOND_JOURNAL, fg=Couleurs.TEXTE,
            font=Polices.MONO, relief="flat", highlightthickness=0, activestyle="none",
            selectbackground=Couleurs.BLEU, selectforeground=Couleurs.BLANC, exportselection=False,
        )
        defil = ttk.Scrollbar(cadre, orient="vertical", command=liste.yview)
        liste.configure(yscrollcommand=defil.set)
        defil.pack(side="right", fill="y")
        liste.pack(fill="both", expand=True)
        liste.codes = []  # type: ignore[attr-defined]
        return liste

    def _ligne_selection(self, parent, liste: tk.Listbox) -> tk.Label:
        ligne = tk.Frame(parent, bg=Couleurs.FOND_CARTE)
        ligne.pack(fill="x")
        lbl = tk.Label(ligne, text="", bg=Couleurs.FOND_CARTE, fg=Couleurs.TEXTE_SECONDAIRE, font=Polices.PETIT)
        lbl.pack(side="left")
        bouton(ligne, "Aucun", lambda: self._selectionner(liste, False), "discret", padx=8, pady=2).pack(side="right")
        bouton(ligne, "Tout", lambda: self._selectionner(liste, True), "discret", padx=8, pady=2).pack(
            side="right", padx=4)
        return lbl

    def _construire_audit(self, parent) -> None:
        c = carte(parent, "3 · Audit et rapport")
        c.pack(fill="x", pady=(8, 0))
        ligne = c.interieur
        self.btn_audit = bouton(ligne, "▶  Lancer l'audit", self._lancer_audit, "principal",
                                font=Polices.BOUTON, padx=18, pady=7)
        self.btn_audit.pack(side="left")
        self.btn_arret = bouton(ligne, "■ Arrêter", self._arreter, "discret", state="disabled")
        self.btn_arret.pack(side="left", padx=6)
        self.btn_rapport = bouton(ligne, "📊 Afficher le rapport", self._afficher_rapport, "succes")
        self.btn_rapport.pack(side="left", padx=(18, 0))
        self.btn_export_xlsx = bouton(ligne, "📊 Excel", lambda: self._exporter("xlsx"))
        self.btn_export_xlsx.pack(side="left", padx=(6, 0))
        self.btn_export_csv = bouton(ligne, "📑 CSV (PPT vierges)", lambda: self._exporter("csv"))
        self.btn_export_csv.pack(side="left", padx=6)
        bouton(ligne, "⚙️ Règle et colonnes", self._configurer_colonnes, "discret").pack(side="right")
        self.case_controle = case(
            c, "  🔎 Contrôler seulement les colonnes « CDP » et « Auditeur » (aucun PPT lu) — "
               "état de traitement « IA BABAYAGA » ou « NON IA »",
            self.var_controle, Couleurs.AMBRE, command=self._changer_controle)
        self.case_controle.pack(fill="x", padx=12)
        self.lbl_regle = tk.Label(c, text="", bg=Couleurs.FOND_CARTE, fg=Couleurs.BLEU_CLAIR,
                                  font=Polices.JOURNAL, justify="left", anchor="w")
        self.lbl_regle.pack(fill="x", padx=12)
        self.lbl_bilan = tk.Label(c, text="", bg=Couleurs.FOND_CARTE, fg=Couleurs.TEXTE_SECONDAIRE,
                                  font=Polices.LABEL, justify="left", anchor="w")
        self.lbl_bilan.pack(fill="x", padx=12, pady=(2, 8))
        self._maj_regle()

    def _construire_journal(self, parent) -> None:
        self.progress = ttk.Progressbar(parent, style="cep.Horizontal.TProgressbar", mode="determinate")
        self.progress.pack(fill="x", pady=(10, 2))
        self.lbl_prog = tk.Label(parent, text="", bg=Couleurs.FOND, fg=Couleurs.TEXTE_SECONDAIRE,
                                 font=Polices.LABEL, anchor="w")
        self.lbl_prog.pack(fill="x")
        self.txt_log = tk.Text(parent, height=8, bg=Couleurs.FOND_JOURNAL, fg=Couleurs.SUCCES,
                               font=Polices.JOURNAL, relief="flat", state="disabled", wrap="word")
        self.txt_log.pack(fill="both", expand=True, pady=(4, 0))

    # ══ Racine : dossier local ou SharePoint, La Poste ════════════
    def _source(self) -> SourceAudit | None:
        if self.var_source.get() == "sharepoint":
            return self._source_sp
        racine = self.var_racine.get().strip()
        return SourceAudit(LOCAL, racine) if racine else None

    def _racine_ok(self) -> bool:
        if self.var_source.get() == "sharepoint":
            return self._source_sp is not None
        source = self._source()
        return source is not None and os.path.isdir(source.racine)

    def _acces(self, source: SourceAudit | None = None):
        """Accès aux fichiers pour la source courante (option La Poste comprise)."""
        source = source or self._source()
        return acces_pour(source, self.var_la_poste.get(), self.params.colonnes.dossier_ppt)

    def _maj_arbo(self) -> None:
        poste = f"{DEP_LAPOSTE}/" if self.var_la_poste.get() else ""
        dossier = self.params.colonnes.dossier_ppt
        self.lbl_arbo.config(text=f"<racine>/{poste}Dep<XX>/<commune>/{dossier + '/' if dossier else ''}"
                                  "cas_analyse_<ID erreur>.pptx  ")

    def _changer_la_poste(self) -> None:
        if self.occupe:
            self.var_la_poste.set(self.params.la_poste)
            return
        self.params.la_poste = self.var_la_poste.get()
        self._sauver()
        self._maj_arbo()
        self._effacer_ids(silencieux=True)
        self._remplir_communes([])           # les communes listées viennent de l'autre arborescence
        self.journaliser(
            f"📮 Communes La Poste : arborescence <racine>/{DEP_LAPOSTE}/Dep<XX>/<commune>"
            if self.params.la_poste else "🗂 Communes hors La Poste : arborescence <racine>/Dep<XX>/<commune>",
            Couleurs.INFO)

    def _changer_source(self, initial: bool = False) -> None:
        sharepoint_choisi = self.var_source.get() == "sharepoint"
        (self.ligne_local if sharepoint_choisi else self.ligne_sp).pack_forget()
        (self.ligne_sp if sharepoint_choisi else self.ligne_local).pack(fill="x")
        if not initial:
            if self.params.source != self.var_source.get():
                self.params.source = self.var_source.get()
                self._sauver()
                self._remplir_communes([])
            self._restaurer_selection()
        self._maj_lbl_source()
        if not initial:
            self._maj_etat()

    def _maj_lbl_source(self, texte: str | None = None, couleur: str | None = None) -> None:
        if texte is None:
            if self.var_source.get() == "local":
                texte, couleur = ("Les fichiers sont lus dans ce dossier (copie OneDrive locale le cas échéant).",
                                  Couleurs.TEXTE_SECONDAIRE)
            elif self._source_sp is None:
                texte, couleur = ("Collez le lien SharePoint du dossier racine (barre d'adresse du navigateur, ou "
                                  "lien « :p:/r/… » de bp_app), puis « Se connecter ». Les PPT sont lus sur le serveur.",
                                  Couleurs.TEXTE_SECONDAIRE)
            else:
                s = self._source_sp
                texte = f"✅ Connecté — {s.libelle}\n   {s.racine}"
                if s.diagnostic:
                    texte += f"\n   {s.diagnostic}"
                couleur = Couleurs.SUCCES
        self.lbl_source.config(text=texte, fg=couleur or Couleurs.TEXTE_SECONDAIRE)

    def _connecter_sharepoint(self, silencieux: bool = False) -> None:
        if self.occupe:
            return
        lien = self.var_lien.get().strip()
        try:
            sharepoint.analyser_lien(lien)
        except sharepoint.LienInvalide as exc:
            if not silencieux:
                messagebox.showwarning("Lien SharePoint", f"Lien inutilisable : {exc}.", parent=self)
            self._maj_lbl_source(f"❌ Lien inutilisable : {exc}", Couleurs.ERREUR)
            return
        if self.params.lien_sharepoint != lien:
            self.params.lien_sharepoint = lien
            self._sauver()
            self._remplir_communes([])
        self._source_sp = None
        self._debut_traitement()
        self._maj_lbl_source("⏳ Connexion au dossier SharePoint…", Couleurs.INFO)
        self.journaliser(f"🌐 Connexion à SharePoint : {lien}", Couleurs.INFO)
        threading.Thread(target=self._executer_connexion, args=(lien, silencieux), daemon=True).start()

    def _executer_connexion(self, lien: str, silencieux: bool) -> None:
        try:
            if sharepoint.navigateur_disponible():
                source = sharepoint.connecter_navigateur(
                    lien, on_etape=lambda m: self.journaliser(f"   · {m}", Couleurs.TEXTE_SECONDAIRE),
                    interactif=not silencieux,
                )
            else:
                source = sharepoint.connecter(lien)
        except Exception as exc:  # noqa: BLE001
            message = str(exc) or exc.__class__.__name__
            self.planifier(lambda: self._echec_connexion(message, silencieux))
            return
        self.planifier(lambda: self._fin_connexion(source))

    def _fin_connexion(self, source: SourceAudit) -> None:
        self._source_sp = source
        self._fin_traitement()
        self.journaliser(f"✅ SharePoint connecté — {source.libelle} : {source.racine}", Couleurs.SUCCES)
        self._maj_lbl_source()
        attente, self._relance_apres_connexion = self._relance_apres_connexion, []
        if attente and self.rapport is not None:
            # Session perdue en cours d'audit : on reprend les communes restantes (la sélection
            # n'est pas rechargée : ce traitement de fond bloquerait la relance).
            self._maj_etat()
            if self.demander_relance(len(attente)):
                self._lancer_audit(attente, fusionner=True)
                return
        self._restaurer_selection()
        self._maj_etat()

    def _echec_connexion(self, message: str, silencieux: bool) -> None:
        self._fin_traitement()
        premiere = message.split("\n")[0]
        self._maj_lbl_source(f"❌ Non connecté — {premiere}", Couleurs.ERREUR)
        self.journaliser(f"❌ SharePoint : {premiere}", Couleurs.ERREUR)
        if not silencieux:
            messagebox.showerror("Connexion SharePoint", message, parent=self)
        self._maj_etat()

    def _oublier_connexion(self) -> None:
        if self.occupe:
            return
        if not messagebox.askyesno("Oublier la connexion", "Oublier la connexion SharePoint de l'outil ?\n"
                                   "Il faudra vous identifier de nouveau dans le navigateur.", parent=self):
            return
        sharepoint.oublier_connexion()
        self._source_sp = None
        self._remplir_communes([])
        self._maj_lbl_source()
        self._maj_etat()
        self.journaliser("🚪 Connexion SharePoint oubliée", Couleurs.INFO)

    def _parcourir_racine(self) -> None:
        actuel = self.var_racine.get().strip()
        chemin = filedialog.askdirectory(title="Dossier racine", initialdir=actuel if os.path.isdir(actuel) else None,
                                         parent=self)
        if chemin:
            self.var_racine.set(os.path.normpath(chemin))
            self._enregistrer_racine()

    def _enregistrer_racine(self) -> None:
        racine = self.var_racine.get().strip()
        if not racine:
            messagebox.showwarning("Dossier racine", "Indiquez un dossier racine.", parent=self)
            return
        if self.params.racine != racine:
            self.params.racine = racine
            self._sauver()
            self._remplir_communes([])
        if os.path.isdir(racine):
            self.journaliser(f"📂 Dossier racine : {racine}", Couleurs.INFO)
        else:
            self.journaliser(f"⚠️ Dossier racine introuvable : {racine}", Couleurs.AVERTISSEMENT)
        self._maj_etat()

    def _verifier_racine(self) -> bool:
        if self.var_source.get() == "sharepoint":
            if self._source_sp is not None:
                return True
            messagebox.showwarning("Dossier SharePoint", "Connectez-vous d'abord au dossier SharePoint "
                                   "(étape 1 : lien puis « 🔗 Se connecter »).", parent=self)
            return False
        racine = self.var_racine.get().strip()
        if os.path.isdir(racine):
            if self.params.racine != racine:
                self.params.racine = racine
                self._sauver()
            return True
        messagebox.showwarning("Dossier racine", f"Dossier introuvable :\n{racine or '(vide)'}", parent=self)
        return False

    # ══ Communes ══════════════════════════════════════════════════
    def _en_fond(self, libelle: str, travail: Callable[[], object], fin: Callable[[object], None]) -> bool:
        """``travail()`` dans un thread, puis ``fin(résultat)`` sur le fil de l'interface."""
        if self.occupe:
            return False
        self._debut_traitement()
        if libelle:
            self.journaliser(libelle, Couleurs.INFO)

        def tache() -> None:
            try:
                resultat = travail()
            except Exception as exc:  # noqa: BLE001
                erreurs.consigner(exc, libelle or "traitement de fond")   # trace complète dans le journal
                message = str(exc) or exc.__class__.__name__
                self.planifier(lambda: (self._fin_traitement(), self.journaliser(f"❌ {message}", Couleurs.ERREUR)))
                return
            def terminer() -> None:
                self._fin_traitement()          # toujours libéré, même si ``fin`` échoue
                fin(resultat)
            self.planifier(terminer)

        threading.Thread(target=tache, daemon=True).start()
        return True

    def _detecter_communes(self) -> None:
        if not self._verifier_racine():
            return
        self._effacer_ids(silencieux=True)
        acces = self._acces()
        ou = f"<racine>/{DEP_LAPOSTE + '/' if self.var_la_poste.get() else ''}Dep<XX>/<commune>"

        def fin(communes) -> None:
            if not communes:
                messagebox.showinfo("Communes", f"Aucune commune trouvée ({ou}).", parent=self)
            avec_fichier = [c.code for c in communes if c.a_fichier]
            self._remplir_communes(communes, selection=avec_fichier)
            sans = len(communes) - len(avec_fichier)
            self.journaliser(f"🔍 {len(communes)} commune(s) détectée(s) sous {ou}"
                             + (f" — {sans} sans fichier audit (non sélectionnée(s))" if sans else ""), Couleurs.INFO)

        self._en_fond("🔍 Recherche des communes…", acces.lister_communes, fin)

    def _renseigner_communes(self) -> None:
        if not self._verifier_racine():
            return
        texte = DialogueSaisie(
            self, "Renseigner des communes",
            "Saisissez ou collez des codes INSEE (séparés par des virgules, espaces ou retours à la ligne), "
            "ou chargez un fichier (colonne « INSEE »). Le dossier Dep<XX> est déduit des deux premiers "
            "caractères du code.",
            "13001, 13055  2A004",
            texte="\n".join(self._codes(self.liste_com, selection=True)),
            colonnes_fichier=COLONNES_INSEE,
        ).montrer()
        if texte is None:
            return
        codes = detection.parser_communes(texte)
        if not codes:
            messagebox.showinfo("Communes", "Aucun code INSEE dans la saisie.", parent=self)
            return
        self._effacer_ids(silencieux=True)
        acces = self._acces()

        def fin(verif) -> None:
            if verif.absentes:
                messagebox.showwarning("Communes introuvables",
                                       f"{len(verif.absentes)} commune(s) sans dossier — ignorée(s) :\n"
                                       + _apercu(verif.absentes), parent=self)
            self._remplir_communes(verif.trouvees, selection=[c.code for c in verif.trouvees])
            self.journaliser(f"✏️ {len(verif.trouvees)} commune(s) renseignée(s)"
                             + (f", {len(verif.absentes)} introuvable(s)" if verif.absentes else ""), Couleurs.INFO)

        self._en_fond(f"🔎 Vérification de {len(codes)} commune(s)…",
                      lambda: detection.verifier_communes(codes, acces.existe, acces.dossier), fin)

    def _renseigner_ids(self, type_ids: str = PAR_ID_ERREUR) -> None:
        """Audit restreint à des ID saisis : ID erreur (🎯) ou ID imm (🆔)."""
        if not self._verifier_racine():
            return
        par_imm = type_ids == PAR_ID_IMM
        nom = self.params.colonnes.id_imm if par_imm else self.params.colonnes.id_erreur
        precedents = self.params.ids_cibles if self.params.type_ids == type_ids else []
        texte = DialogueSaisie(
            self, f"Auditer seulement des {nom}",
            (f"Collez les {nom} à auditer (séparés par des virgules, espaces ou retours à la ligne), "
             f"ou chargez un fichier (colonne « {nom} »). "
             + ("La commune est donnée par le code INSEE de l'ID : 5 caractères après « ID- » "
                "(ID-58006000005V → 58006) ou segment entre les deux premiers « / » "
                "(IMB/04112/X/04L6 → 04112). "
                if par_imm else "La commune est déduite du code INSEE en préfixe. ")
             + "Seules leurs lignes ciblées (CDP = Auditeur = valeur attendue) sont auditées."),
            "ID-58006000005V  IMB/04112/X/04L6" if par_imm else "13001_2, 13001_15  2A004_1",
            texte="\n".join(precedents),
            colonnes_fichier=COLONNES_ID_IMM if par_imm else COLONNES_ID,
        ).montrer()
        if texte is None:
            return
        acces = self._acces()

        def fin(saisie) -> None:
            problemes = []
            if saisie.absents:
                ids = [i for v in saisie.absents.values() for i in v]
                problemes.append(f"{len(saisie.absents)} commune(s) sans dossier — leurs {len(ids)} {nom} sont "
                                 "ignorés :\n" + _apercu(list(saisie.absents)))
                self.journaliser(f"⚠ {len(ids)} {nom} ignoré(s) : {len(saisie.absents)} commune(s) sans dossier",
                                 Couleurs.AVERTISSEMENT)
            if saisie.non_reconnus:
                problemes.append(f"{len(saisie.non_reconnus)} valeur(s) sans code INSEE lisible : leur commune "
                                 "ne peut pas être déduite (formats acceptés : ID-<insee>…, IMB/<insee>/…) — "
                                 "ignorée(s). Ajoutez leur commune à la main si besoin :\n"
                                 + _apercu(saisie.non_reconnus))
                self.journaliser(f"⚠ {len(saisie.non_reconnus)} {nom} sans code INSEE ignoré(s) : "
                                 + ", ".join(saisie.non_reconnus[:5]), Couleurs.AVERTISSEMENT)
            if saisie.codes_sans_id:
                problemes.append("Codes INSEE saisis sans numéro d'ID (format <insee>_<numéro>) — ignorés :\n"
                                 + _apercu(saisie.codes_sans_id))
            if problemes:
                messagebox.showwarning(nom, "\n\n".join(problemes), parent=self)
            if not saisie.groupes:
                format_ = "ID-58006000005V ou IMB/04112/X/04L6" if par_imm else "13001_2"
                messagebox.showinfo(nom, f"Aucun {nom} exploitable (format attendu : {format_}).", parent=self)
                return
            self.ids_cibles = saisie.groupes
            self.type_cibles = type_ids
            self.params.ids_cibles = saisie.ids
            self.params.type_ids = type_ids
            self._remplir_communes(saisie.trouvees, selection=list(saisie.groupes))
            self._maj_perimetre()
            self.journaliser(f"{'🆔' if par_imm else '🎯'} {saisie.nb_ids} {nom} saisi(s) sur "
                             f"{len(saisie.groupes)} commune(s) — seules leurs lignes seront auditées", Couleurs.INFO)

        self._en_fond(f"🔎 Vérification des {nom} saisis…",
                      lambda: detection.verifier_ids(texte, acces.existe, type_ids, acces.dossier), fin)

    def _vider_communes(self) -> None:
        if self.occupe or not (self.liste_com.codes or self.ids_cibles):
            return
        nombre = len(self.liste_com.codes)
        self._effacer_ids(silencieux=True)
        self._remplir_communes([])
        self.journaliser(f"🗑 Liste des communes vidée ({nombre} commune(s))", Couleurs.INFO)

    def _vider_ids(self) -> None:
        if self.occupe or not self.ids_cibles:
            return
        nombre = sum(len(v) for v in self.ids_cibles.values())
        self._effacer_ids(silencieux=True)
        self._remplir_communes([])
        self.journaliser(f"🗑 {nombre} {self._nom_ids()} saisi(s) vidé(s), avec leurs communes", Couleurs.INFO)

    def _effacer_ids(self, silencieux: bool = False) -> None:
        if not self.ids_cibles and not self.params.ids_cibles:
            return
        self.ids_cibles = {}
        self.params.ids_cibles = []
        self._sauver()
        self._maj_perimetre()
        self._maj_etat()
        if not silencieux:
            self.journaliser("🗂 Audit des communes entières (ID saisis oubliés)", Couleurs.INFO)

    def _maj_perimetre(self) -> None:
        if not self.ids_cibles:
            self.cadre_perimetre.pack_forget()
            return
        ids = [i for v in self.ids_cibles.values() for i in v]
        apercu = ", ".join(ids[:10]) + (f"… (+{len(ids) - 10})" if len(ids) > 10 else "")
        self.lbl_perimetre.config(
            text=f"{'🆔' if self.type_cibles == PAR_ID_IMM else '🎯'} Audit limité à {len(ids)} "
                 f"{self._nom_ids()} sur {len(self.ids_cibles)} commune(s) : {apercu}")
        self.cadre_perimetre.pack(fill="x", pady=(6, 0), after=self.btn_det_com.master)

    def _nom_ids(self) -> str:
        return self.params.colonnes.id_imm if self.type_cibles == PAR_ID_IMM else self.params.colonnes.id_erreur

    def _ids_pour(self, communes: list[str]) -> dict[str, list[str]] | None:
        if not self.ids_cibles:
            return None
        return {c: self.ids_cibles[c] for c in communes if c in self.ids_cibles}

    def _remplir_communes(self, communes, selection: list[str] | None = None) -> None:
        self._remplir(self.liste_com, [
            (c.code, f"{c.code:<7} Dep{c.departement:<3}" + ("" if c.a_fichier else "  (sans fichier audit)"))
            for c in communes
        ], selection)
        self._sauver_selection()
        self._maj_etat()

    def _communes_choisies(self) -> list[str]:
        return self._codes(self.liste_com, selection=True)

    @staticmethod
    def _remplir(liste: tk.Listbox, elements: list[tuple[str, str]], selection=None) -> None:
        liste.delete(0, tk.END)
        liste.codes = [code for code, _ in elements]
        if elements:
            liste.insert(tk.END, *(texte for _, texte in elements))
        voulus = set(liste.codes if selection is None else selection)
        debut = None
        for rang, code in enumerate(liste.codes + [None]):
            if code is not None and code in voulus:
                debut = rang if debut is None else debut
            elif debut is not None:
                liste.selection_set(debut, rang - 1)
                debut = None

    @staticmethod
    def _codes(liste: tk.Listbox, selection: bool = False) -> list[str]:
        if not selection:
            return list(liste.codes)
        return [liste.codes[i] for i in liste.curselection()]

    def _selectionner(self, liste: tk.Listbox, tout: bool) -> None:
        if tout:
            liste.selection_set(0, tk.END)
        else:
            liste.selection_clear(0, tk.END)
        self._sauver_selection()
        self._maj_etat()

    def _restaurer_selection(self) -> None:
        """Recharge les communes (ou ID) du dernier lancement, s'ils existent toujours — en arrière-plan."""
        if not self._racine_ok():
            return
        try:
            acces = self._acces()
        except Exception:  # noqa: BLE001 — session pas encore établie
            return
        ids_cibles, communes = list(self.params.ids_cibles), list(self.params.communes)
        if ids_cibles:
            type_ids = self.params.type_ids
            groupes = detection.grouper(ids_cibles, type_ids)

            def fin_ids(verif) -> None:
                self.ids_cibles = {c.code: groupes[c.code] for c in verif.trouvees}
                self.type_cibles = type_ids
                voulues = [c for c in communes if c in self.ids_cibles] or list(self.ids_cibles)
                self._remplir_communes(verif.trouvees, selection=voulues)
                self._maj_perimetre()

            self._en_fond("", lambda: detection.verifier_communes(list(groupes), acces.existe, acces.dossier), fin_ids)
            return
        if not communes:
            return
        self._en_fond("", lambda: detection.verifier_communes(communes, acces.existe, acces.dossier),
                      lambda verif: self._remplir_communes(verif.trouvees))

    # ══ Audit ═════════════════════════════════════════════════════
    def _lancer_audit(self, communes: list[str] | None = None, fusionner: bool = False) -> None:
        """``fusionner`` : ré-audit de quelques communes, fusionné dans le rapport en cours."""
        if self.occupe or not self._verifier_racine():
            return
        fusionner = fusionner and self.rapport is not None
        communes = communes if communes is not None else self._communes_choisies()
        if not communes:
            messagebox.showinfo("Audit", "Sélectionnez au moins une commune (étape 2).", parent=self)
            return
        self._sauver_selection()
        self._debut_traitement()
        if not fusionner:
            self._vider_journal_ui()
        source, params, la_poste = self._source(), self.params, self.var_la_poste.get()
        controle = self.rapport.controle_seul if fusionner else self.var_controle.get()
        ids = self._ids_pour(communes)
        self.journaliser(("🔎 Contrôle CDP / Auditeur" if controle else "🚀 Audit")
                         + f" de {len(communes)} commune(s)" + (" — 📮 La Poste" if la_poste else "")
                         + (" — PPT non lus" if controle else ""), Couleurs.INFO)
        if ids is not None:
            self.journaliser(f"🎯 Limité à {sum(len(v) for v in ids.values())} {self._nom_ids()} saisi(s)",
                             Couleurs.INFO)
        self.journaliser(f"🗂 Source : {source.libelle} — {source.affichage}", Couleurs.TEXTE_SECONDAIRE)
        self.journaliser(self._texte_regle(controle), Couleurs.TEXTE_SECONDAIRE)
        self.journaliser(SEPARATEUR, Couleurs.SEPARATEUR)
        threading.Thread(target=self._executer_audit, args=(communes, source, params, la_poste, ids,
                                                             self.type_cibles, fusionner, controle),
                         daemon=True).start()

    def _etat_reseau(self, etat: str) -> None:
        messages = {
            "coupure": (f"📡 Réseau / SharePoint injoignable — audit en pause, nouvel essai toutes les "
                        f"{SONDE_S} s (abandon après {ATTENTE_MAX_S // 60} min)", Couleurs.AVERTISSEMENT),
            "retabli": ("📡 Réseau rétabli — reprise de l'audit (les communes interrompues sont relancées)",
                        Couleurs.SUCCES),
            "abandon": ("📡 Réseau toujours coupé — les communes restantes sont marquées « non auditées »",
                        Couleurs.ERREUR),
            "session": ("🔒 Session SharePoint perdue (navigateur fermé ou session expirée) — les communes "
                        "restantes sont marquées « à relancer »", Couleurs.ERREUR),
        }
        if etat in messages:
            self.journaliser(*messages[etat])

    def _executer_audit(self, communes, source: SourceAudit, params: Parametres, la_poste: bool, ids,
                        type_ids: str, fusionner: bool = False, controle: bool = False) -> None:
        try:
            with acces_pour(source, la_poste, params.colonnes.dossier_ppt) as acces:
                garde = GardeReseau(getattr(acces, "sonder", lambda: True), self._arret.is_set,
                                    on_etat=self._etat_reseau)
                rapport = auditer_communes(
                    communes, source, acces, params.colonnes, la_poste=la_poste,
                    on_progression=self._progresser,
                    on_resultat=lambda r: self.journaliser(*_ligne_audit(r)),
                    doit_arreter=self._arret.is_set,
                    paralleles=params.paralleles, paralleles_ppt=params.paralleles_ppt,
                    ids=ids, type_ids=type_ids, garde=garde, controle_seul=controle,
                )
        except Exception as exc:  # noqa: BLE001 — filet de sécurité
            message = str(exc) or exc.__class__.__name__
            self.journaliser(f"❌ Audit interrompu : {message}", Couleurs.ERREUR)
            self.planifier(self._fin_traitement)
            return
        self.planifier(lambda: self._fin_audit(rapport, fusionner, garde.session_perdue))

    def _fin_audit(self, rapport: RapportAudit, fusionner: bool = False, session_perdue: str = "") -> None:
        interrompu = self._arret.is_set()
        if fusionner and self.rapport is not None:
            precedent = self.rapport
            precedent.remplacer(rapport.communes)
            precedent.duree += rapport.duree
            rapport = precedent
        self.rapport = rapport
        self.journaliser(SEPARATEUR, Couleurs.SEPARATEUR)
        for ligne in p.resume(rapport):
            self.journaliser(f"📊 {ligne}", Couleurs.SUCCES)
        if interrompu:
            self.journaliser("⏹ Audit arrêté à la demande — rapport partiel", Couleurs.AVERTISSEMENT)
        self._fin_traitement()
        self.lbl_bilan.config(text="\n".join(p.resume(rapport)))
        if any(TELECHARGEMENT_INTERDIT in (c.message or "") for c in rapport.communes):
            self.journaliser("⛔ Téléchargement des fichiers SharePoint interdit depuis cet appareil "
                             "(stratégie de l'organisation)", Couleurs.ERREUR)
            messagebox.showwarning("Accès SharePoint limité par votre organisation",
                                   sharepoint_rest.TelechargementInterdit.EXPLICATION, parent=self)
        if self._fenetre_rapport_ouverte():
            self.fenetre_rapport.rafraichir(rapport)
        a_relancer = rapport.non_auditees_reseau
        if a_relancer and session_perdue:
            # Relancer tout de suite échouerait : il faut d'abord se reconnecter.
            self._relance_apres_connexion = list(a_relancer)
            self.journaliser(f"🔒 {p.nombre(len(a_relancer))} commune(s) non auditée(s) : session SharePoint "
                             "perdue — reconnectez-vous (« 🔗 Se connecter ») : leur relance sera proposée "
                             "aussitôt, et ajoutée au rapport actuel", Couleurs.AVERTISSEMENT)
        elif a_relancer:
            self.journaliser(f"📡 {p.nombre(len(a_relancer))} commune(s) non auditée(s) faute de réseau — "
                             "à relancer (le rapport les compte « en échec »)", Couleurs.AVERTISSEMENT)
        if not interrompu:
            self._afficher_rapport()
        if a_relancer and not interrompu and not session_perdue and self.demander_relance(len(a_relancer)):
            self._lancer_audit(a_relancer, fusionner=True)

    def demander_relance(self, nombre: int) -> bool:
        return messagebox.askyesno(
            "Communes non auditées",
            f"{nombre} commune(s) n'ont pas pu être auditées : le réseau ou SharePoint était injoignable.\n\n"
            "Les relancer maintenant ? Leurs résultats seront ajoutés au rapport actuel.", parent=self)

    def _arreter(self) -> None:
        self._arret.set()
        self.btn_arret.config(state="disabled")

    # ══ Rapport et exports ════════════════════════════════════════
    def _afficher_rapport(self) -> None:
        if self.rapport is None:
            return
        if self._fenetre_rapport_ouverte():
            self.fenetre_rapport.rafraichir(self.rapport)
            self.fenetre_rapport.lift()
            self.fenetre_rapport.focus_force()
            return
        self.fenetre_rapport = FenetreRapport(self, self.rapport, on_exporter=self._exporter)

    def _fenetre_rapport_ouverte(self) -> bool:
        """Fenêtre du rapport ouverte **et du même mode** que le rapport (sinon elle est refermée :
        PPT et contrôle CDP / Auditeur n'ont ni les mêmes colonnes ni les mêmes indicateurs)."""
        fenetre = self.fenetre_rapport
        if fenetre is None or not fenetre.winfo_exists():
            return False
        if self.rapport is not None and fenetre.controle != self.rapport.controle_seul:
            fenetre.destroy()
            self.fenetre_rapport = None
            return False
        return True

    def _quoi_exporte(self) -> str:
        if self.rapport is not None and self.rapport.controle_seul:
            return f"ligne(s) « {self.rapport.colonnes.valeur_cible} »"
        return "ligne(s) à PPT vierge"

    def _exporter(self, format: str = "xlsx", chemin: str | None = None, ouvrir: bool | None = None) -> str | None:
        """Exporte le rapport (``xlsx`` : 4 onglets ; ``csv`` : lignes à PPT vierge — ou « IA BABAYAGA »
        en contrôle CDP / Auditeur seul —, toutes colonnes)."""
        if self.rapport is None:
            return None
        parent = self.fenetre_rapport if (self.fenetre_rapport and self.fenetre_rapport.winfo_exists()) else self
        if format == "csv" and not self.rapport.nb_a_exporter and chemin is None:
            aucun = (f"Aucune ligne « {self.rapport.colonnes.valeur_cible} »" if self.rapport.controle_seul
                     else "Aucun PPT vierge")
            if not messagebox.askyesno("Export", f"{aucun} dans ce rapport : le CSV ne contiendra que "
                                       "les en-têtes. L'exporter quand même ?", parent=parent):
                return None
        libelle, motif = FORMATS.get(format, FORMATS["xlsx"])
        if chemin is None:
            dossier = self.params.dossier_export if os.path.isdir(self.params.dossier_export) else None
            chemin = filedialog.asksaveasfilename(
                parent=parent, title=f"Exporter — {libelle}", defaultextension=f".{format}",
                initialdir=dossier, initialfile=nom_fichier_defaut(self.rapport, format),
                filetypes=[(libelle, motif), ("Tous les fichiers", "*.*")],
            )
            if not chemin:
                return None
        try:
            chemin = exporter(self.rapport, chemin, format)
        except OSError as exc:
            messagebox.showerror("Export", f"Le fichier n'a pas pu être écrit :\n{exc}\n\n"
                                 "S'il est ouvert dans Excel, fermez-le puis réessayez.", parent=parent)
            return None
        self.params.dossier_export = os.path.dirname(chemin)
        self._sauver()
        self.journaliser(f"💾 Export ({libelle}) : {chemin} — {p.nombre(self.rapport.nb_a_exporter)} "
                         f"{self._quoi_exporte()}", Couleurs.INFO)
        if ouvrir is None:
            ouvrir = messagebox.askyesno("Export", f"Fichier enregistré :\n{chemin}\n\nL'ouvrir dans Excel ?",
                                         parent=parent)
        if ouvrir:
            ouvrir_fichier(chemin)
        return chemin

    def _configurer_colonnes(self) -> None:
        resultat = DialogueColonnes(self, self.params.colonnes).montrer()
        if resultat is None:
            return
        self.params.colonnes = resultat
        self._sauver()
        self._maj_regle()
        self._maj_arbo()
        self.journaliser("⚙️ Règle et colonnes mises à jour — relancez l'audit pour en tenir compte", Couleurs.INFO)

    def _texte_regle(self, controle: bool) -> str:
        col = self.params.colonnes
        if controle:
            return (f"🔎 « {col.valeur_cible} » si {col.cdp} et {col.auditeur} = « {col.valeur_cible} » "
                    "(casse comprise), sinon « NON IA » — PPT non lus")
        return f"🔎 Lignes ciblées : {col.libelle_regle()}"

    def _maj_regle(self) -> None:
        self.lbl_regle.config(text=self._texte_regle(self.var_controle.get()))

    def _changer_controle(self) -> None:
        if self.occupe:
            self.var_controle.set(self.params.controle_seul)
            return
        self.params.controle_seul = self.var_controle.get()
        self._sauver()
        self._maj_regle()
        self.journaliser("🔎 Contrôle CDP / Auditeur seul : les PPT ne seront pas lus — relancez l'audit"
                         if self.params.controle_seul else
                         "🖼️ Audit des PPT réactivé — relancez l'audit", Couleurs.INFO)

    # ══ État de l'interface ═══════════════════════════════════════
    def _debut_traitement(self) -> None:
        self.occupe = True
        self._arret.clear()
        self._maj_etat()

    def _fin_traitement(self) -> None:
        self.occupe = False
        self._maj_etat()

    def _maj_etat(self) -> None:
        racine_ok = self._racine_ok()
        libre = not self.occupe

        def etat(condition: bool) -> str:
            return "normal" if condition and libre else "disabled"

        self.btn_connecter.config(state=etat(True),
                                  text="🔄 Reconnecter" if self._source_sp is not None else "🔗 Se connecter")
        self.btn_oublier.config(state=etat(True))
        for radio in self.choix_source.values():
            radio.config(state=etat(True))
        self.case_la_poste.config(state=etat(True))
        self.case_controle.config(state=etat(True))
        nb_com, nb_com_sel = len(self.liste_com.codes), len(self.liste_com.curselection())
        self.lbl_com.config(text=f"{nb_com_sel}/{nb_com} sélectionnée(s)")
        for b in (self.btn_det_com, self.btn_saisie_com, self.btn_saisie_ids, self.btn_saisie_imm):
            b.config(state=etat(racine_ok))
        self.btn_effacer_ids.config(state=etat(True))
        self.btn_vider_com.config(state=etat(bool(self.liste_com.codes or self.ids_cibles)))
        self.btn_vider_ids.config(state=etat(bool(self.ids_cibles)))
        self.btn_audit.config(state=etat(racine_ok and nb_com_sel > 0))
        self.btn_arret.config(state="normal" if self.occupe else "disabled")
        a_rapport = self.rapport is not None
        for b in (self.btn_rapport, self.btn_export_xlsx, self.btn_export_csv):
            b.config(state=etat(a_rapport))
        if a_rapport and self.rapport.controle_seul:
            self.btn_export_csv.config(text=f"📑 CSV ({p.nombre(self.rapport.nb_ia)} "
                                            f"{self.rapport.colonnes.valeur_cible})")
        elif a_rapport:
            self.btn_export_csv.config(text=f"📑 CSV ({p.nombre(self.rapport.nb_vierges)} PPT vierges)")

    # ══ Persistance ═══════════════════════════════════════════════
    def _sauver(self) -> None:
        if not enregistrer(self.params, self.fichier_config):
            self.journaliser(f"⚠️ Configuration non enregistrée (fichier inaccessible : {self.fichier_config})",
                             Couleurs.AVERTISSEMENT)

    def _sauver_selection(self) -> None:
        self.params.communes = self._communes_choisies()
        self._sauver()

    # ══ File thread → interface ═══════════════════════════════════
    def planifier(self, rappel: Callable[[], None]) -> None:
        self._file.put(rappel)

    def journaliser(self, message: str, couleur: str = Couleurs.SUCCES) -> None:
        self.planifier(lambda: self._ecrire_journal(message, couleur))

    def _vider_file(self) -> None:
        """Exécute les rappels des threads. Une erreur dans l'un d'eux est consignée et
        n'arrête **jamais** la file (avant : la file s'arrêtait, l'outil restait figé)."""
        try:
            for _ in range(500):
                try:
                    rappel = self._file.get_nowait()
                except queue.Empty:
                    break
                self._executer_rappel(rappel)
        finally:
            try:
                self.after(PERIODE_FILE, self._vider_file)
            except tk.TclError:                     # fenêtre détruite
                pass

    def _executer_rappel(self, rappel: Callable[[], None]) -> None:
        try:
            rappel()
        except Exception as exc:  # noqa: BLE001
            self.report_callback_exception(type(exc), exc, exc.__traceback__)

    def report_callback_exception(self, type_, valeur, tb) -> None:
        """Erreur dans un rappel Tk : consignée et affichée ; l'outil reste utilisable."""
        resume = erreurs.consigner(valeur, "rappel de l'interface", "".join(traceback.format_exception(type_, valeur, tb)))
        try:
            self._ecrire_journal(f"❌ Erreur imprévue (détails dans {chemins.JOURNAL_ERREURS}) : {resume}",
                                 Couleurs.ERREUR)
        except Exception:  # noqa: BLE001
            pass

    def traiter_file(self) -> None:
        """Vide la file immédiatement (utilisé par les tests)."""
        while True:
            try:
                rappel = self._file.get_nowait()
            except queue.Empty:
                return
            self._executer_rappel(rappel)

    def _ecrire_journal(self, message: str, couleur: str) -> None:
        tag = f"c{couleur.replace('#', '')}"
        self.txt_log.config(state="normal")
        self.txt_log.tag_config(tag, foreground=couleur)
        self.txt_log.insert(tk.END, message + "\n", tag)
        self.txt_log.see(tk.END)
        self.txt_log.config(state="disabled")

    def _vider_journal_ui(self) -> None:
        self.txt_log.config(state="normal")
        self.txt_log.delete("1.0", tk.END)
        self.txt_log.config(state="disabled")

    def _progresser(self, fait: int, total: int, libelle: str = "") -> None:
        def maj():
            self.progress["maximum"] = max(total, 1)
            self.progress["value"] = fait
            self.lbl_prog.config(text=f"{fait}/{total} — {libelle}")
        self.planifier(maj)


def _apercu(elements: list[str], nombre: int = 40) -> str:
    texte = ", ".join(elements[:nombre])
    return texte + (f"… (+{len(elements) - nombre})" if len(elements) > nombre else "")


def _ligne_audit(c: AuditCommune) -> tuple[str, str]:
    e = p.etat(c)
    if not c.lisible:
        return f"{e.icone} {c.commune} — {c.message}", Couleurs.ERREUR
    if c.controle_seul:
        texte = (f"{e.icone} {c.commune} — {p.nombre(c.nb_lignes)} ligne(s) · {p.nombre(c.nb_ia)} IA BABAYAGA · "
                 f"{p.nombre(c.nb_non_ia)} NON IA · {p.duree(c.duree)}")
        for a in c.avertissements:
            texte += f"\n   ⚠ {a}"
        return texte, Couleurs.AVERTISSEMENT if c.avertissements else Couleurs.SUCCES
    texte = (f"{e.icone} {c.commune} — {p.nombre(c.nb_lignes)} ligne(s) ciblée(s) · "
             f"{p.nombre(c.nb_avec_image)} avec image · {p.nombre(c.nb_vierges)} vierge(s)"
             + (f" · {p.nombre(c.nb_manquants)} introuvable(s)/illisible(s)" if c.nb_manquants else "")
             + f" · {p.duree(c.duree)}")
    for a in c.avertissements:
        texte += f"\n   ⚠ {a}"
    couleur = Couleurs.AVERTISSEMENT if (c.nb_vierges or c.nb_manquants or c.avertissements) else Couleurs.SUCCES
    return texte, couleur
