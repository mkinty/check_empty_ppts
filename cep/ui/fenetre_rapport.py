"""Fenêtre « Rapport » : même disposition que celle d'audit_validation_finale.

    - indicateurs (communes, lignes ciblées, avec image, vierges, introuvables),
      barre de répartition ;
    - tableau des communes, triable, filtrable par texte et par état ;
    - pour la commune sélectionnée : ses lignes ciblées (ID imm, ID erreur,
      ligne, Analyse nombre de Logement, CDP, Auditeur, statut du PPT, détail), filtrables par statut ;
    - **un clic sur une ligne ouvre son PPT** (PowerPoint, ou PowerPoint Online
      pour SharePoint) ; case « Ouvrir le PPT au clic » pour le désactiver ;
    - copie des ID imm à PPT vierge (commune, communes affichées, ou lignes
      sélectionnées avec Ctrl+C), séparateur au choix ;
    - export Excel et CSV via le rappel fourni par la fenêtre principale.

**Contrôle CDP / Auditeur seul** (``rapport.controle_seul``) : indicateurs « IA
BABAYAGA » / « NON IA », colonne « État de traitement », filtres et copie des ID imm
« IA BABAYAGA » ; pas de PPT à ouvrir.

La fenêtre ne fait aucun traitement : elle affiche un :class:`RapportAudit`.
"""

from __future__ import annotations

from collections.abc import Callable
import time
import tkinter as tk
from tkinter import ttk

from ..models.audit import AuditCommune, LigneCible, RapportAudit, StatutPpt
from ..services.export import ouvrir_fichier
from ..views import presentation as p
from .composants import AMBRE_STATUT, ROUGE_STATUT, VERT_STATUT, BarreSegmentee, bouton, case, champ
from .theme import Couleurs, Polices

_COLONNES = [
    ("dep", "Dép.", 56, "w"),
    ("commune", "Commune", 80, "w"),
    ("lignes", "Lignes", 58, "e"),
    ("ppts", "PPT", 50, "e"),
    ("image", "Avec image", 82, "e"),
    ("vierges", "Vierges", 66, "e"),
    ("manquants", "Manquants", 80, "e"),
    ("etat", "État", 160, "w"),
]
_DETAIL = [
    ("imm", "ID imm", 128, "w"),
    ("id", "ID erreur", 96, "w"),
    ("ligne", "Ligne", 50, "e"),
    ("analyse", "Analyse nombre de Logement", 170, "w"),
    ("cdp", "CDP", 104, "w"),
    ("auditeur", "Auditeur", 104, "w"),
    ("statut", "Statut PPT", 150, "w"),
    ("detail", "Détail", 260, "w"),
]
_FILTRES = {
    "Toutes": None,
    "⚠️ PPT à traiter": "a-traiter",
    "✅ Tous avec image": "complete",
    "∅ Aucune ligne ciblée": "vide",
    "❌ En échec": "echec",
}
_FILTRES_PPT = {
    "Tous les PPT": None,
    "⬜ Vierges": (StatutPpt.VIERGE,),
    "🖼️ Avec image": (StatutPpt.AVEC_IMAGE,),
    "❓ Introuvables / illisibles": (StatutPpt.ABSENT, StatutPpt.ILLISIBLE, StatutPpt.SANS_ID),
}
# Contrôle CDP / Auditeur seul
_COLONNES_CONTROLE = [
    ("dep", "Dép.", 56, "w"),
    ("commune", "Commune", 80, "w"),
    ("lignes", "Lignes", 64, "e"),
    ("ia", "IA BABAYAGA", 96, "e"),
    ("nonia", "NON IA", 70, "e"),
    ("etat", "État", 190, "w"),
]
_FILTRES_CONTROLE = {
    "Toutes": None,
    "🤖 Avec lignes IA BABAYAGA": "avec-ia",
    "👤 Aucune ligne IA BABAYAGA": "sans-ia",
    "❌ En échec": "echec",
}
_FILTRES_ETAT = {
    "Toutes les lignes": None,
    "🤖 IA BABAYAGA": True,
    "👤 NON IA": False,
}
_SEP = "\x1f"


class FenetreRapport(tk.Toplevel):
    def __init__(self, parent, rapport: RapportAudit, on_exporter: Callable[[str], None] | None = None,
                 ouvrir: Callable[[str], bool] = ouvrir_fichier):
        super().__init__(parent)
        # Le mode est fixé à la construction : l'application recrée la fenêtre s'il change.
        self.controle = rapport.controle_seul
        self._colonnes = _COLONNES_CONTROLE if self.controle else _COLONNES
        self._filtres = _FILTRES_CONTROLE if self.controle else _FILTRES
        self._filtres_detail = _FILTRES_ETAT if self.controle else _FILTRES_PPT
        self._mot = "IA BABAYAGA" if self.controle else "vierges"
        self._titre = ("Rapport — contrôle CDP / Auditeur (PPT non lus)" if self.controle
                       else "Rapport — PPT avec ou sans image")
        self.title(f"📊 {self._titre}")
        self.geometry("1500x820")
        self.minsize(1120, 620)
        self.configure(bg=Couleurs.FOND)
        self.rapport = rapport
        self.on_exporter = on_exporter
        self.ouvrir = ouvrir

        self.var_recherche = tk.StringVar()
        self.var_filtre = tk.StringVar(value="Toutes")
        self.var_filtre_ppt = tk.StringVar(value=next(iter(self._filtres_detail)))
        self.var_separateur = tk.StringVar(value="ligne")
        self.var_ouvrir_clic = tk.BooleanVar(value=True)
        self._tri = ("commune", False)
        self._dernier_ouvert = ("", 0.0)
        self.var_recherche.trace_add("write", lambda *_: self._remplir())

        self._construire()
        self.rafraichir(rapport)

    # ── Construction ──────────────────────────────────────────────
    def _construire(self) -> None:
        entete = tk.Frame(self, bg=Couleurs.FOND_HEADER)
        entete.pack(fill="x")
        tk.Label(entete, text=f"  📊  {self._titre}", font=Polices.TITRE,
                 bg=Couleurs.FOND_HEADER, fg=Couleurs.TEXTE).pack(side="left", pady=10)
        self.lbl_meta = tk.Label(entete, text="", bg=Couleurs.FOND_HEADER,
                                 fg=Couleurs.TEXTE_SECONDAIRE, font=Polices.PETIT, justify="right")
        self.lbl_meta.pack(side="right", padx=16)

        self._construire_pied()
        corps = tk.Frame(self, bg=Couleurs.FOND)
        corps.pack(fill="both", expand=True, padx=16, pady=12)

        tuiles = tk.Frame(corps, bg=Couleurs.FOND)
        tuiles.pack(fill="x")
        self.tuiles = {}
        tuiles_mode = [
            ("communes", "Communes contrôlées", Couleurs.BORDURE),
            ("lignes", "Lignes contrôlées (ID imm)", Couleurs.BORDURE),
            ("ia", "🤖 IA BABAYAGA", VERT_STATUT),
            ("nonia", "👤 NON IA", AMBRE_STATUT),
            ("echec", "❌ Communes en échec", ROUGE_STATUT),
        ] if self.controle else [
            ("communes", "Communes auditées", Couleurs.BORDURE),
            ("lignes", "Lignes ciblées (ID imm)", Couleurs.BORDURE),
            ("image", "🖼️ Avec image", VERT_STATUT),
            ("vierges", "⬜ Sans image (vierge)", AMBRE_STATUT),
            ("manquants", "❓ Introuvables / illisibles", ROUGE_STATUT),
        ]
        for rang, (cle, libelle, accent) in enumerate(tuiles_mode):
            cadre = tk.Frame(tuiles, bg=Couleurs.FOND_CARTE, highlightbackground=Couleurs.BORDURE,
                             highlightthickness=1)
            cadre.grid(row=0, column=rang, sticky="nsew", padx=(0 if rang == 0 else 8, 0))
            tuiles.columnconfigure(rang, weight=1)
            tk.Frame(cadre, bg=accent, width=4).pack(side="left", fill="y")
            dedans = tk.Frame(cadre, bg=Couleurs.FOND_CARTE)
            dedans.pack(side="left", fill="both", expand=True, padx=12, pady=8)
            tk.Label(dedans, text=libelle, bg=Couleurs.FOND_CARTE, fg=Couleurs.TEXTE_SECONDAIRE,
                     font=Polices.LABEL).pack(anchor="w")
            valeur = tk.Label(dedans, text="", bg=Couleurs.FOND_CARTE, fg=Couleurs.TEXTE,
                              font=("Segoe UI", 20, "bold"))
            valeur.pack(anchor="w")
            detail = tk.Label(dedans, text="", bg=Couleurs.FOND_CARTE, fg=Couleurs.TEXTE_SECONDAIRE,
                              font=Polices.PETIT)
            detail.pack(anchor="w")
            self.tuiles[cle] = (valeur, detail)

        self.barre = BarreSegmentee(corps, hauteur=10, bg=Couleurs.FOND)
        self.barre.pack(fill="x", pady=(10, 2))
        legende = tk.Frame(corps, bg=Couleurs.FOND)
        legende.pack(fill="x", pady=(0, 2))
        legendes = (((VERT_STATUT, "🤖 IA BABAYAGA"), (AMBRE_STATUT, "👤 NON IA")) if self.controle else
                    ((VERT_STATUT, "🖼️ avec image"), (AMBRE_STATUT, "⬜ vierges"),
                     (ROUGE_STATUT, "❓ introuvables / illisibles")))
        for couleur, texte in legendes:
            tk.Label(legende, text="●", fg=couleur, bg=Couleurs.FOND, font=Polices.LABEL).pack(side="left")
            tk.Label(legende, text=texte, fg=Couleurs.TEXTE_SECONDAIRE, bg=Couleurs.FOND,
                     font=Polices.PETIT).pack(side="left", padx=(2, 14))
        self.lbl_regle = tk.Label(corps, text="", bg=Couleurs.FOND, fg=Couleurs.TEXTE_SECONDAIRE,
                                  font=Polices.PETIT, anchor="w", justify="left")
        self.lbl_regle.pack(fill="x", pady=(0, 8))

        outils = tk.Frame(corps, bg=Couleurs.FOND)
        outils.pack(fill="x", pady=(0, 6))
        tk.Label(outils, text="🔎", bg=Couleurs.FOND, fg=Couleurs.TEXTE_SECONDAIRE,
                 font=Polices.LABEL).pack(side="left")
        champ(outils, self.var_recherche, width=24).pack(side="left", padx=(4, 10))
        filtre = ttk.Combobox(outils, textvariable=self.var_filtre, values=list(self._filtres),
                              state="readonly", width=26 if self.controle else 20, style="cep.TCombobox")
        filtre.pack(side="left")
        filtre.bind("<<ComboboxSelected>>", lambda e: self._remplir())
        tk.Label(outils, text="Séparateur :", bg=Couleurs.FOND, fg=Couleurs.TEXTE_SECONDAIRE,
                 font=Polices.PETIT).pack(side="left", padx=(16, 4))
        ttk.Combobox(outils, textvariable=self.var_separateur, values=list(p.SEPARATEURS_COPIE),
                     state="readonly", width=12, style="cep.TCombobox").pack(side="left")
        self.btn_copier_affiches = bouton(outils, f"📋 Copier les ID imm {self._mot} affichés",
                                          self._copier_affiches, "principal")
        self.btn_copier_affiches.pack(side="right")

        panneaux = tk.PanedWindow(corps, orient="horizontal", bg=Couleurs.FOND, sashwidth=6,
                                  bd=0, sashrelief="flat")
        panneaux.pack(fill="both", expand=True)

        gauche = tk.Frame(panneaux, bg=Couleurs.FOND)
        self.arbre = ttk.Treeview(gauche, columns=[c[0] for c in self._colonnes], show="headings",
                                  style="cep.Treeview", selectmode="browse")
        for cle, libelle, largeur, ancre in self._colonnes:
            self.arbre.heading(cle, text=libelle, command=lambda c=cle: self._trier(c))
            self.arbre.column(cle, width=largeur, anchor=ancre, stretch=cle == "etat")
        self.arbre.tag_configure("a-traiter", foreground=AMBRE_STATUT)
        self.arbre.tag_configure("complete", foreground=Couleurs.SUCCES)
        self.arbre.tag_configure("echec", foreground=Couleurs.ROUGE)
        self.arbre.tag_configure("vide", foreground=Couleurs.TEXTE_SECONDAIRE)
        self.arbre.tag_configure("avec-ia", foreground=Couleurs.SUCCES)
        self.arbre.tag_configure("sans-ia", foreground=Couleurs.TEXTE_SECONDAIRE)
        defil = ttk.Scrollbar(gauche, orient="vertical", command=self.arbre.yview)
        self.arbre.configure(yscrollcommand=defil.set)
        defil.pack(side="right", fill="y")
        self.arbre.pack(fill="both", expand=True)
        self.arbre.bind("<<TreeviewSelect>>", lambda e: self._afficher_detail())
        self.lbl_aucun = tk.Label(gauche, text="", bg=Couleurs.FOND, fg=Couleurs.TEXTE_SECONDAIRE,
                                  font=Polices.PETIT)
        self.lbl_aucun.pack(anchor="w")
        panneaux.add(gauche, minsize=560, width=640)

        droite = tk.Frame(panneaux, bg=Couleurs.FOND_CARTE, highlightbackground=Couleurs.BORDURE,
                          highlightthickness=1)
        self.lbl_commune = tk.Label(droite, text="Sélectionnez une commune", bg=Couleurs.FOND_CARTE,
                                    fg=Couleurs.TEXTE, font=Polices.SOUS_TITRE, anchor="w")
        self.lbl_commune.pack(fill="x", padx=12, pady=(10, 0))
        self.lbl_messages = tk.Label(droite, text="", bg=Couleurs.FOND_CARTE, fg=Couleurs.TEXTE_SECONDAIRE,
                                     font=Polices.PETIT, justify="left", anchor="w", wraplength=620)
        self.lbl_messages.pack(fill="x", padx=12, pady=(2, 6))
        actions = tk.Frame(droite, bg=Couleurs.FOND_CARTE)
        actions.pack(fill="x", padx=12)
        self.btn_copier_commune = bouton(actions, f"📋 Copier les ID imm {self._mot}", self._copier_commune,
                                         "principal", state="disabled")
        self.btn_copier_commune.pack(side="left")
        self.btn_ouvrir_ppt = bouton(actions, "▶ Ouvrir le PPT", self._ouvrir_selection, "succes",
                                     state="disabled")
        if not self.controle:                       # contrôle seul : aucun PPT à ouvrir
            self.btn_ouvrir_ppt.pack(side="left", padx=6)
        self.btn_ouvrir_audit = bouton(actions, "📄 Fichier audit", self._ouvrir_audit, "discret",
                                       state="disabled")
        self.btn_ouvrir_audit.pack(side="left")
        filtre_ppt = ttk.Combobox(actions, textvariable=self.var_filtre_ppt, values=list(self._filtres_detail),
                                  state="readonly", width=24, style="cep.TCombobox")
        filtre_ppt.pack(side="right")
        filtre_ppt.bind("<<ComboboxSelected>>", lambda e: self._afficher_detail())

        cadre_detail = tk.Frame(droite, bg=Couleurs.FOND_CARTE)
        cadre_detail.pack(fill="both", expand=True, padx=12, pady=8)
        self.detail = ttk.Treeview(cadre_detail, columns=[c[0] for c in _DETAIL], show="headings",
                                   style="cep.Treeview", selectmode="extended")
        for cle, libelle, largeur, ancre in _DETAIL:
            if cle == "statut" and self.controle:
                libelle = "État de traitement"
            self.detail.heading(cle, text=libelle)
            self.detail.column(cle, width=largeur, minwidth=40, anchor=ancre, stretch=cle == "detail")
        for etat in p.ETATS_PPT.values():
            self.detail.tag_configure(etat.cle, foreground={
                "avec-image": Couleurs.SUCCES, "vierge": AMBRE_STATUT}.get(etat.cle, Couleurs.ROUGE))
        self.detail.tag_configure(p.ETAT_IA.cle, foreground=Couleurs.SUCCES)
        self.detail.tag_configure(p.ETAT_NON_IA.cle, foreground=Couleurs.TEXTE_SECONDAIRE)
        defil_x = ttk.Scrollbar(cadre_detail, orient="horizontal", command=self.detail.xview)
        defil_y = ttk.Scrollbar(cadre_detail, orient="vertical", command=self.detail.yview)
        self.detail.configure(xscrollcommand=defil_x.set, yscrollcommand=defil_y.set)
        defil_x.pack(side="bottom", fill="x")
        defil_y.pack(side="right", fill="y")
        self.detail.pack(fill="both", expand=True)
        self.detail.bind("<ButtonRelease-1>", self._clic_detail)
        self.detail.bind("<Return>", lambda e: self._ouvrir_selection())
        self.detail.bind("<Control-c>", lambda e: self._copier_selection_detail())
        self.detail.bind("<<TreeviewSelect>>", lambda e: self._maj_bouton_ouvrir())
        bas = tk.Frame(droite, bg=Couleurs.FOND_CARTE)
        bas.pack(fill="x", padx=12, pady=(0, 8))
        if self.controle:
            self.var_ouvrir_clic.set(False)
        else:
            case(bas, "Ouvrir le PPT au clic", self.var_ouvrir_clic).pack(side="left")
        tk.Label(bas, text=("Ctrl+C : copier les ID imm sélectionnés" if self.controle else
                            "Entrée : ouvrir le PPT · Ctrl+C : copier les ID imm sélectionnés"),
                 bg=Couleurs.FOND_CARTE, fg=Couleurs.TEXTE_TERTIAIRE, font=Polices.PETIT).pack(side="right")
        panneaux.add(droite, minsize=520, stretch="always")

    def _construire_pied(self) -> None:
        pied = tk.Frame(self, bg=Couleurs.FOND_PANNEAU)
        pied.pack(fill="x", side="bottom")
        self.lbl_statut = tk.Label(pied, text="", bg=Couleurs.FOND_PANNEAU, fg=Couleurs.SUCCES, font=Polices.LABEL)
        self.lbl_statut.pack(side="left", padx=16)
        bouton(pied, "Fermer", self.destroy, "discret").pack(side="right", padx=16, pady=10)
        if self.on_exporter:
            for texte, format in ((f"📑 CSV ({'IA BABAYAGA' if self.controle else 'PPT vierges'})", "csv"),
                                  ("📊 Excel", "xlsx")):
                bouton(pied, texte, lambda f=format: self.on_exporter(f), "secondaire").pack(
                    side="right", padx=(0, 8), pady=10)
            tk.Label(pied, text="Exporter :", bg=Couleurs.FOND_PANNEAU, fg=Couleurs.TEXTE_SECONDAIRE,
                     font=Polices.PETIT).pack(side="right", padx=(0, 6))

    # ── Données ───────────────────────────────────────────────────
    def rafraichir(self, rapport: RapportAudit) -> None:
        self.rapport = r = rapport
        if self.controle:
            self._rafraichir_controle(r)
        else:
            self._rafraichir_ppt(r)
        racine = r.racine if len(r.racine) <= 70 else "…" + r.racine[-69:]
        cible = f" · 🎯 {p.nombre(r.nb_ids_demandes)} ID saisis" if r.par_ids else ""
        self.lbl_meta.config(text=f"{racine}\n{r.libelle_source}{cible} · {r.date:%d/%m/%Y %H:%M} · "
                                  f"{p.duree(r.duree)}")
        selection = self._commune_selectionnee()
        self._remplir()
        if selection and self.arbre.exists(selection.commune):
            self.arbre.selection_set(selection.commune)
            self.arbre.see(selection.commune)
        elif not selection:
            premiere = next((c.commune for c in self._communes_filtrees() if c.ids_a_copier), None)
            if premiere:
                self.arbre.selection_set(premiere)
                self.arbre.see(premiere)
        self._afficher_detail()

    def _rafraichir_controle(self, r: RapportAudit) -> None:
        total = r.nb_lignes
        cible = r.colonnes.valeur_cible
        valeurs = {
            "communes": (p.nombre(r.nb_communes), f"{len(r.communes_avec_ia)} avec ligne(s) « {cible} »"),
            "lignes": (p.nombre(total), f"{p.nombre(len(r.ids_imm_ia))} ID imm « {cible} »"),
            "ia": (p.nombre(r.nb_ia), f"{p.pourcent(r.nb_ia / total if total else None)} des lignes"),
            "nonia": (p.nombre(r.nb_non_ia), f"{p.pourcent(r.nb_non_ia / total if total else None)} des lignes"),
            "echec": (p.nombre(len(r.en_echec)), "fichier audit introuvable ou illisible"),
        }
        for cle, (valeur, detail) in valeurs.items():
            self.tuiles[cle][0].config(text=valeur)
            self.tuiles[cle][1].config(text=detail)
        self.barre.definir((r.nb_ia, VERT_STATUT), (r.nb_non_ia, AMBRE_STATUT))
        self.lbl_regle.config(text=f"État de traitement « {cible} » si {r.colonnes.libelle_regle()} ; "
                                   f"« NON IA » sinon   ·   PPT non lus")

    def _rafraichir_ppt(self, r: RapportAudit) -> None:
        total = r.nb_lignes
        valeurs = {
            "communes": (p.nombre(r.nb_communes), f"{len(r.communes_avec_vierges)} avec PPT vierge(s) · "
                                                  f"{len(r.en_echec)} en échec"),
            "lignes": (p.nombre(total), f"{p.nombre(r.nb_ppts)} PPT distinct(s)"),
            "image": (p.nombre(r.nb_avec_image), f"{p.pourcent(r.nb_avec_image / total if total else None)} des lignes"),
            "vierges": (p.nombre(r.nb_vierges), f"{p.pourcent(r.taux_vierges)} des lignes · "
                                                f"{p.nombre(r.nb_ppts_vierges)} PPT"),
            "manquants": (p.nombre(r.nb_manquants),
                          f"{p.pourcent(r.nb_manquants / total if total else None)} des lignes"),
        }
        for cle, (valeur, detail) in valeurs.items():
            self.tuiles[cle][0].config(text=valeur)
            self.tuiles[cle][1].config(text=detail)
        self.barre.definir((r.nb_avec_image, VERT_STATUT), (r.nb_vierges, AMBRE_STATUT),
                           (r.nb_manquants, ROUGE_STATUT))
        self.lbl_regle.config(text=f"Lignes ciblées : {r.colonnes.libelle_regle()}   ·   PPT : "
                                   f"<commune>/{r.colonnes.dossier_ppt or '.'}/cas_analyse_<ID erreur>.pptx")

    def _communes_filtrees(self) -> list[AuditCommune]:
        recherche = self.var_recherche.get().strip().lower()
        etat_voulu = self._filtres.get(self.var_filtre.get())
        resultat = []
        for c in self.rapport.communes:
            if etat_voulu and p.etat(c).cle != etat_voulu:
                continue
            if recherche and recherche not in " ".join(
                [c.commune, f"dep{c.departement}", *(x for l in c.lignes for x in (l.id_imm, l.id_erreur))]
            ).lower():
                continue
            resultat.append(c)
        cle, inverse = self._tri
        return sorted(resultat, key=lambda c: _cle_tri(c, cle), reverse=inverse)

    def _remplir(self) -> None:
        selection = self.arbre.selection()
        self.arbre.delete(*self.arbre.get_children())
        communes = self._communes_filtrees()
        for c in communes:
            e = p.etat(c)
            lue = c.lisible

            def n(valeur: int) -> str:
                return p.nombre(valeur) if lue else "—"
            if self.controle:
                chiffres = (n(c.nb_lignes), n(c.nb_ia), n(c.nb_non_ia))
            else:
                chiffres = (n(c.nb_lignes), n(c.nb_ppts), n(c.nb_avec_image), n(c.nb_vierges), n(c.nb_manquants))
            self.arbre.insert("", "end", iid=c.commune, tags=(e.cle,), values=(
                f"Dep{c.departement}", c.commune, *chiffres, e.texte + ("  ⚠" if c.avertissements else ""),
            ))
        gardees = [iid for iid in selection if self.arbre.exists(iid)]
        if gardees:
            self.arbre.selection_set(gardees)
        nb_ids = len({i for c in communes for i in c.ids_a_copier})
        quoi = "« IA BABAYAGA »" if self.controle else "à PPT vierge"
        self.lbl_aucun.config(text="Aucune commune ne correspond." if not communes
                              else f"{len(communes)} commune(s) affichée(s) · {p.nombre(nb_ids)} ID imm {quoi}")
        self.btn_copier_affiches.config(text=f"📋 Copier les ID imm {self._mot} affichés ({p.nombre(nb_ids)})",
                                        state="normal" if nb_ids else "disabled")

    def _trier(self, cle: str) -> None:
        actuelle, inverse = self._tri
        self._tri = (cle, not inverse if actuelle == cle else False)
        for c, libelle, *_ in self._colonnes:
            fleche = (" ▼" if self._tri[1] else " ▲") if c == cle else ""
            self.arbre.heading(c, text=libelle + fleche)
        self._remplir()

    def _commune_selectionnee(self) -> AuditCommune | None:
        selection = self.arbre.selection() if hasattr(self, "arbre") else ()
        return self.rapport.commune(selection[0]) if selection else None

    def _lignes_affichees(self, c: AuditCommune) -> list[LigneCible]:
        voulus = self._filtres_detail.get(self.var_filtre_ppt.get())
        if self.controle:
            return [l for l in c.lignes if voulus is None or l.ia is voulus]
        return [l for l in c.lignes if voulus is None or l.statut in voulus]

    def _afficher_detail(self) -> None:
        self.detail.delete(*self.detail.get_children())
        c = self._commune_selectionnee()
        if c is None:
            self.lbl_commune.config(text="Sélectionnez une commune")
            self.lbl_messages.config(text="")
            for b in (self.btn_copier_commune, self.btn_ouvrir_ppt, self.btn_ouvrir_audit):
                b.config(state="disabled")
            return
        e = p.etat(c)
        self.lbl_commune.config(text=f"{e.icone}  {c.commune} — Dep{c.departement} · {e.libelle}")
        lignes = []
        if c.chemin:
            lignes.append(f"📄 {c.chemin}")
        if c.dossier_ppt:
            lignes.append(f"📁 PPT : {c.dossier_ppt}")
        if not c.lisible:
            lignes.append(f"❌ {c.message}")
        lignes.extend(f"⚠ {a}" for a in c.avertissements)
        if c.lisible and self.controle:
            lignes.append(f"{p.nombre(c.nb_lignes)} ligne(s) contrôlée(s) sur {p.nombre(c.nb_lignes_lues)} · "
                          f"{p.nombre(c.nb_ia)} IA BABAYAGA · {p.nombre(c.nb_non_ia)} NON IA")
        elif c.lisible:
            lignes.append(f"{p.nombre(c.nb_lignes)} ligne(s) ciblée(s) sur {p.nombre(c.nb_lignes_lues)} · "
                          f"{p.nombre(c.nb_avec_image)} avec image · {p.nombre(c.nb_vierges)} vierge(s) · "
                          f"{p.nombre(c.nb_manquants)} introuvable(s) / illisible(s)")
        self.lbl_messages.config(text="\n".join(lignes))
        for l in self._lignes_affichees(c):
            ep = p.etat_ppt(l)
            self.detail.insert("", "end", iid=f"{c.commune}{_SEP}{l.ligne}", tags=(ep.cle,),
                               values=(l.id_imm, l.id_erreur, l.ligne, l.analyse_log, l.cdp, l.auditeur, ep.texte, l.detail))
        ids = c.ids_a_copier
        self.btn_copier_commune.config(state="normal" if ids else "disabled",
                                       text=f"📋 Copier les ID imm {self._mot} ({p.nombre(len(ids))})")
        self.btn_ouvrir_audit.config(state="normal" if c.chemin else "disabled")
        self._maj_bouton_ouvrir()

    def _ligne(self, iid: str) -> LigneCible | None:
        code, _, numero = iid.partition(_SEP)
        c = self.rapport.commune(code)
        if c is None or not numero.isdigit():
            return None
        return next((l for l in c.lignes if l.ligne == int(numero)), None)

    def _maj_bouton_ouvrir(self) -> None:
        selection = self.detail.selection()
        ligne = self._ligne(selection[0]) if selection else None
        self.btn_ouvrir_ppt.config(state="normal" if ligne is not None and ligne.lien else "disabled")

    # ── Ouverture des PPT ─────────────────────────────────────────
    def _clic_detail(self, event) -> None:
        if not self.var_ouvrir_clic.get() or event.state & 0x0005:      # Maj / Ctrl : sélection multiple
            return
        if self.detail.identify_region(event.x, event.y) != "cell":
            return
        iid = self.detail.identify_row(event.y)
        if iid:
            self.ouvrir_ligne(iid)

    def ouvrir_ligne(self, iid: str) -> bool:
        """Ouvre le PPT de la ligne ``iid`` (anti-rebond : un double-clic n'ouvre qu'une fois)."""
        ligne = self._ligne(iid)
        if ligne is None:
            return False
        if not ligne.lien:
            self._statut(f"❓ {ligne.id_erreur or ligne.id_imm} : pas de PPT à ouvrir — {ligne.detail}")
            return False
        dernier, quand = self._dernier_ouvert
        if dernier == iid and time.monotonic() - quand < 1.5:
            return False
        self._dernier_ouvert = (iid, time.monotonic())
        ok = self.ouvrir(ligne.lien)
        self._statut(f"▶ Ouverture du PPT {ligne.id_erreur}…" if ok else f"⚠ Impossible d'ouvrir {ligne.lien}")
        return ok

    def _ouvrir_selection(self) -> None:
        selection = self.detail.selection()
        if selection:
            self._dernier_ouvert = ("", 0.0)
            self.ouvrir_ligne(selection[0])

    def _ouvrir_audit(self) -> None:
        c = self._commune_selectionnee()
        if c is not None and c.chemin:
            self.ouvrir(c.chemin)

    # ── Copie ─────────────────────────────────────────────────────
    def _copier(self, ids: list[str]) -> None:
        if not ids:
            return
        separateur = p.SEPARATEURS_COPIE.get(self.var_separateur.get(), "\n")
        self.clipboard_clear()
        self.clipboard_append(p.texte_ids(ids, separateur))
        self.update_idletasks()
        self._statut(f"✓ {p.nombre(len(ids))} ID imm copié(s) dans le presse-papiers")

    def _copier_commune(self) -> None:
        c = self._commune_selectionnee()
        if c is not None:
            self._copier(c.ids_a_copier)

    def _copier_affiches(self) -> None:
        self._copier(list(dict.fromkeys(i for c in self._communes_filtrees() for i in c.ids_a_copier)))

    def _copier_selection_detail(self) -> None:
        lignes = [self._ligne(iid) for iid in self.detail.selection()]
        self._copier(list(dict.fromkeys(l.id_imm for l in lignes if l is not None and l.id_imm)))

    def _statut(self, texte: str) -> None:
        self.lbl_statut.config(text=texte)
        self.after(4000, lambda: self.lbl_statut.winfo_exists() and self.lbl_statut.config(text=""))


def _cle_tri(c: AuditCommune, cle: str):
    return {
        "dep": (c.departement, c.commune),
        "commune": c.commune,
        "lignes": c.nb_lignes,
        "ppts": c.nb_ppts,
        "image": c.nb_avec_image,
        "vierges": c.nb_vierges,
        "manquants": c.nb_manquants,
        "ia": c.nb_ia,
        "nonia": c.nb_non_ia,
        "etat": p.etat(c).cle,
    }[cle]
