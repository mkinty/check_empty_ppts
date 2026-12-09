"""Résultats de l'audit : ligne ciblée, commune, rapport complet.

Une **ligne ciblée** est une ligne du fichier audit dont CDP et Auditeur valent
« IA BABAYAGA » (cf. ``models.colonnes``). Son PPT
``cas_analyse_<ID erreur>.pptx`` est contrôlé et reçoit un statut :

    AVEC_IMAGE  au moins une vraie image sur une diapositive
    VIERGE      aucune image, ou seulement le cadre photo vide du modèle
    ABSENT      aucun PPT à ce nom dans le dossier de la commune
    ILLISIBLE   fichier corrompu, ou format .ppt (PowerPoint 97-2003)
    SANS_ID     ligne sans ID erreur : impossible de nommer son PPT

Plusieurs ID imm partagent souvent le même ID erreur, donc le même PPT : il
n'est lu qu'une fois, son résultat vaut pour toutes ses lignes.

**Contrôle CDP / Auditeur seul** (``RapportAudit.controle_seul``) : aucun PPT n'est
lu. Toutes les lignes du fichier audit portant un identifiant sont reprises, avec
un **état de traitement** :

    « IA BABAYAGA »  CDP et Auditeur valent « IA BABAYAGA » (casse comprise)
    « NON IA »       sinon

Ces objets ne dépendent d'aucune bibliothèque externe ni de l'interface.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import datetime
from enum import Enum

from .colonnes import ColonnesCible
from .source import SourceAudit

# Ce que l'utilisateur peut saisir pour restreindre l'audit.
PAR_ID_ERREUR, PAR_ID_IMM = "id_erreur", "id_imm"

# État de traitement d'une ligne en mode « contrôle CDP / Auditeur seul ».
NON_IA = "NON IA"


class StatutAudit(Enum):
    """Issue de la lecture du fichier audit d'une commune."""

    OK = "ok"
    INTROUVABLE = "introuvable"   # aucun audit_*.xlsx
    ERREUR = "erreur"             # onglet / colonne absent, fichier illisible…


class StatutPpt(Enum):
    AVEC_IMAGE = "avec_image"
    VIERGE = "vierge"
    ABSENT = "absent"
    ILLISIBLE = "illisible"
    SANS_ID = "sans_id"


# Statuts qui demandent une action (PPT à compléter ou à retrouver).
A_TRAITER = (StatutPpt.VIERGE, StatutPpt.ABSENT, StatutPpt.ILLISIBLE, StatutPpt.SANS_ID)


@dataclass
class AnalysePpt:
    """Résultat de la lecture d'un PPT."""

    statut: StatutPpt
    detail: str = ""
    nb_images: int = 0            # images trouvées sur les diapositives (vides comprises)
    nb_images_vides: int = 0      # dont images unies (cadre photo vide du modèle)


@dataclass
class LigneCible:
    """Une ligne ciblée du fichier audit et le statut de son PPT."""

    ligne: int
    id_imm: str
    id_erreur: str
    cdp: str
    auditeur: str
    analyse_log: str = ""         # « Analyse nombre de Logement »
    statut: StatutPpt = StatutPpt.ABSENT
    detail: str = ""
    ppt: str = ""                 # chemin local, ou adresse SharePoint du PPT (vide si introuvable)
    lien: str = ""                # ce qu'on ouvre au clic : fichier local ou lien « :p:/r … ?web=1 »
    valeurs: list[str] = field(default_factory=list)   # toutes les cellules de la ligne (export)
    etat_traitement: str = ""     # contrôle seul : « IA BABAYAGA » ou « NON IA » (vide sinon)
    ia: bool = False              # contrôle seul : CDP et Auditeur valent la valeur cible

    @property
    def vierge(self) -> bool:
        return self.statut is StatutPpt.VIERGE


@dataclass
class AuditCommune:
    commune: str
    departement: str
    statut: StatutAudit = StatutAudit.OK
    chemin: str = ""              # fichier audit lu (chemin ou adresse)
    dossier_ppt: str = ""         # dossier où les PPT ont été cherchés
    message: str = ""
    lignes: list[LigneCible] = field(default_factory=list)
    entetes: list[str] = field(default_factory=list)   # en-têtes de toutes les colonnes (export)
    nb_lignes_lues: int = 0       # lignes de données du fichier
    avertissements: list[str] = field(default_factory=list)
    duree: float = 0.0
    ids_demandes: list[str] = field(default_factory=list)
    ids_introuvables: list[str] = field(default_factory=list)
    reseau: bool = False          # non auditée : serveur injoignable (à relancer)
    session_expiree: bool = False  # échec d'authentification (session à vérifier)
    controle_seul: bool = False   # CDP / Auditeur contrôlés, PPT non lus

    @property
    def lisible(self) -> bool:
        return self.statut is StatutAudit.OK

    @property
    def nb_lignes(self) -> int:
        return len(self.lignes)

    def nb(self, statut: StatutPpt) -> int:
        return sum(1 for l in self.lignes if l.statut is statut)

    @property
    def nb_avec_image(self) -> int:
        return self.nb(StatutPpt.AVEC_IMAGE)

    @property
    def nb_vierges(self) -> int:
        return self.nb(StatutPpt.VIERGE)

    @property
    def nb_manquants(self) -> int:
        """PPT introuvables, illisibles, ou ligne sans ID erreur."""
        return sum(1 for l in self.lignes if l.statut in (StatutPpt.ABSENT, StatutPpt.ILLISIBLE, StatutPpt.SANS_ID))

    @property
    def nb_ppts(self) -> int:
        """PPT distincts concernés (un PPT par ID erreur)."""
        return len({l.id_erreur.upper() for l in self.lignes if l.id_erreur})

    @property
    def lignes_vierges(self) -> list[LigneCible]:
        return [l for l in self.lignes if l.vierge]

    @property
    def ids_imm_vierges(self) -> list[str]:
        return list(dict.fromkeys(l.id_imm for l in self.lignes if l.vierge and l.id_imm))

    # ── Contrôle CDP / Auditeur seul ──────────────────────────────
    @property
    def nb_ia(self) -> int:
        return sum(1 for l in self.lignes if l.ia)

    @property
    def nb_non_ia(self) -> int:
        return self.nb_lignes - self.nb_ia

    @property
    def ids_imm_ia(self) -> list[str]:
        return list(dict.fromkeys(l.id_imm for l in self.lignes if l.ia and l.id_imm))

    # ── Lignes à exporter / copier (selon le mode) ─────────────────
    def a_exporter(self, l: LigneCible) -> bool:
        return l.ia if self.controle_seul else l.vierge

    @property
    def ids_a_copier(self) -> list[str]:
        return self.ids_imm_ia if self.controle_seul else self.ids_imm_vierges


@dataclass
class RapportAudit:
    communes: list[AuditCommune] = field(default_factory=list)
    date: datetime = field(default_factory=datetime.now)
    duree: float = 0.0
    source: SourceAudit | None = None
    la_poste: bool = False
    colonnes: ColonnesCible = field(default_factory=ColonnesCible)
    par_ids: bool = False
    type_ids: str = PAR_ID_ERREUR
    controle_seul: bool = False   # CDP / Auditeur contrôlés seulement, PPT non lus

    # ── Communes ──────────────────────────────────────────────────
    @property
    def nb_communes(self) -> int:
        return len(self.communes)

    @property
    def lues(self) -> list[AuditCommune]:
        return [c for c in self.communes if c.lisible]

    @property
    def en_echec(self) -> list[AuditCommune]:
        return [c for c in self.communes if not c.lisible]

    @property
    def communes_avec_vierges(self) -> list[AuditCommune]:
        return [c for c in self.lues if c.nb_vierges]

    def commune(self, code: str) -> AuditCommune | None:
        return next((c for c in self.communes if c.commune == code), None)

    @property
    def non_auditees_reseau(self) -> list[str]:
        """Communes non auditées faute de réseau : à relancer telles quelles."""
        return [c.commune for c in self.communes if c.reseau]

    def remplacer(self, communes: list[AuditCommune]) -> None:
        """Remplace (ou ajoute) des communes ré-auditées, en gardant l'ordre."""
        nouvelles = {c.commune: c for c in communes}
        self.communes = [nouvelles.pop(c.commune, c) for c in self.communes] + list(nouvelles.values())

    # ── Lignes ────────────────────────────────────────────────────
    @property
    def lignes(self) -> list[tuple[AuditCommune, LigneCible]]:
        return [(c, l) for c in self.lues for l in c.lignes]

    @property
    def nb_lignes(self) -> int:
        return sum(c.nb_lignes for c in self.lues)

    def nb(self, statut: StatutPpt) -> int:
        return sum(c.nb(statut) for c in self.lues)

    @property
    def nb_avec_image(self) -> int:
        return self.nb(StatutPpt.AVEC_IMAGE)

    @property
    def nb_vierges(self) -> int:
        return self.nb(StatutPpt.VIERGE)

    @property
    def nb_manquants(self) -> int:
        return sum(c.nb_manquants for c in self.lues)

    @property
    def nb_ppts(self) -> int:
        return sum(c.nb_ppts for c in self.lues)

    @property
    def nb_ppts_vierges(self) -> int:
        return sum(len({l.id_erreur.upper() for l in c.lignes_vierges}) for c in self.lues)

    @property
    def ids_imm_vierges(self) -> list[str]:
        return list(dict.fromkeys(i for c in self.lues for i in c.ids_imm_vierges))

    # ── Contrôle CDP / Auditeur seul ──────────────────────────────
    @property
    def nb_ia(self) -> int:
        return sum(c.nb_ia for c in self.lues)

    @property
    def nb_non_ia(self) -> int:
        return sum(c.nb_non_ia for c in self.lues)

    @property
    def communes_avec_ia(self) -> list[AuditCommune]:
        return [c for c in self.lues if c.nb_ia]

    @property
    def ids_imm_ia(self) -> list[str]:
        return list(dict.fromkeys(i for c in self.lues for i in c.ids_imm_ia))

    @property
    def nb_a_exporter(self) -> int:
        """Lignes de l'export principal : état « IA BABAYAGA » (contrôle seul), sinon PPT vierges."""
        return self.nb_ia if self.controle_seul else self.nb_vierges

    @property
    def taux_vierges(self) -> float | None:
        return self.nb_vierges / self.nb_lignes if self.nb_lignes else None

    # ── Périmètre restreint (ID saisis) ───────────────────────────
    @property
    def nb_ids_demandes(self) -> int:
        return sum(len(c.ids_demandes) for c in self.communes)

    @property
    def ids_introuvables(self) -> list[str]:
        return [i for c in self.communes for i in c.ids_introuvables]

    @property
    def libelle_source(self) -> str:
        base = self.source.libelle if self.source else "Dossier local"
        return base + (" · 📮 La Poste" if self.la_poste else "")

    @property
    def racine(self) -> str:
        return self.source.affichage if self.source else ""
