"""Formats d'affichage partagés par la fenêtre du rapport, le journal et les exports.

Nombres groupés par milliers, pourcentages à une décimale, libellés de statut
avec icône : la couleur ne porte jamais seule l'information.
"""

from __future__ import annotations

from collections.abc import Iterable
from dataclasses import dataclass

from ..models.audit import NON_IA, AuditCommune, LigneCible, RapportAudit, StatutAudit, StatutPpt

ESPACE_FINE = " "

SEPARATEURS_COPIE = {
    "ligne": "\n",
    "virgule": ", ",
    "point-virgule": ";",
    "espace": " ",
}


def nombre(valeur: int) -> str:
    return f"{valeur:,}".replace(",", ESPACE_FINE)


def pourcent(taux: float | None) -> str:
    if taux is None:
        return "—"
    valeur = round(taux * 100, 1)
    texte = f"{valeur:.0f}" if valeur.is_integer() else f"{valeur:.1f}".replace(".", ",")
    return f"{texte}{ESPACE_FINE}%"


def duree(secondes: float) -> str:
    if secondes < 60:
        return f"{secondes:.1f} s".replace(".", ",")
    minutes, reste = divmod(int(round(secondes)), 60)
    return f"{minutes} min {reste:02d} s"


@dataclass(frozen=True)
class Etat:
    cle: str
    icone: str
    libelle: str

    @property
    def texte(self) -> str:
        return f"{self.icone} {self.libelle}"


# ── Communes ──────────────────────────────────────────────────────
ETAT_COMPLETE = Etat("complete", "✅", "Tous avec image")
ETAT_A_TRAITER = Etat("a-traiter", "⚠️", "PPT à traiter")
ETAT_VIDE = Etat("vide", "∅", "Aucune ligne ciblée")
ETAT_INTROUVABLE = Etat("echec", "⛔", "Fichier introuvable")
ETAT_ERREUR = Etat("echec", "❌", "Erreur de lecture")
# Contrôle CDP / Auditeur seul
ETAT_AVEC_IA = Etat("avec-ia", "🤖", "Lignes IA BABAYAGA")
ETAT_SANS_IA = Etat("sans-ia", "👤", "Aucune ligne IA BABAYAGA")
ETAT_SANS_LIGNE = Etat("vide", "∅", "Aucune ligne")


def etat(c: AuditCommune) -> Etat:
    if c.statut is StatutAudit.INTROUVABLE:
        return ETAT_INTROUVABLE
    if c.statut is StatutAudit.ERREUR:
        return ETAT_ERREUR
    if c.controle_seul:
        if not c.nb_lignes:
            return ETAT_SANS_LIGNE
        return ETAT_AVEC_IA if c.nb_ia else ETAT_SANS_IA
    if not c.nb_lignes:
        return ETAT_VIDE
    return ETAT_A_TRAITER if (c.nb_vierges or c.nb_manquants) else ETAT_COMPLETE


# ── PPT ───────────────────────────────────────────────────────────
ETATS_PPT = {
    StatutPpt.AVEC_IMAGE: Etat("avec-image", "🖼️", "Avec image"),
    StatutPpt.VIERGE: Etat("vierge", "⬜", "Sans image (vierge)"),
    StatutPpt.ABSENT: Etat("absent", "❓", "PPT introuvable"),
    StatutPpt.ILLISIBLE: Etat("illisible", "❌", "PPT illisible"),
    StatutPpt.SANS_ID: Etat("sans-id", "∅", "Sans ID erreur"),
}


ETAT_IA = Etat("ia", "🤖", "IA BABAYAGA")
ETAT_NON_IA = Etat("non-ia", "👤", NON_IA)


def etat_ppt(ligne: LigneCible) -> Etat:
    """Statut du PPT, ou état de traitement en contrôle CDP / Auditeur seul."""
    if ligne.etat_traitement:
        return Etat("ia", "🤖", ligne.etat_traitement) if ligne.ia else ETAT_NON_IA
    return ETATS_PPT[ligne.statut]


def texte_ids(ids: Iterable[str], separateur: str = "\n") -> str:
    return separateur.join(ids)


def resume(r: RapportAudit) -> list[str]:
    """Bilan en quelques lignes (journal, étape 3)."""
    if r.controle_seul:
        return _resume_controle(r)
    lignes = [
        f"{nombre(r.nb_communes)} commune(s) auditée(s) — {nombre(len(r.communes_avec_vierges))} avec PPT vierge(s), "
        f"{nombre(len(r.en_echec))} en échec"
        + (f" (dont {nombre(len(r.non_auditees_reseau))} non auditée(s) faute de réseau)"
           if r.non_auditees_reseau else ""),
        f"{nombre(r.nb_lignes)} ligne(s) « {r.colonnes.valeur_cible} » — {nombre(r.nb_avec_image)} avec image, "
        f"{nombre(r.nb_vierges)} sans image (vierge) ({pourcent(r.taux_vierges)}), "
        f"{nombre(r.nb_manquants)} PPT introuvable(s) / illisible(s)",
        f"{nombre(r.nb_ppts)} PPT distinct(s) contrôlé(s), dont {nombre(r.nb_ppts_vierges)} vierge(s) — "
        f"{nombre(len(r.ids_imm_vierges))} ID imm concerné(s)",
    ]
    return lignes + _resume_ids(r)


def _resume_controle(r: RapportAudit) -> list[str]:
    cible = r.colonnes.valeur_cible
    return [
        f"{nombre(r.nb_communes)} commune(s) contrôlée(s) (CDP / Auditeur seulement, PPT non lus) — "
        f"{nombre(len(r.communes_avec_ia))} avec ligne(s) « {cible} », {nombre(len(r.en_echec))} en échec"
        + (f" (dont {nombre(len(r.non_auditees_reseau))} non contrôlée(s) faute de réseau)"
           if r.non_auditees_reseau else ""),
        f"{nombre(r.nb_lignes)} ligne(s) — {nombre(r.nb_ia)} « {cible} » "
        f"({pourcent(r.nb_ia / r.nb_lignes if r.nb_lignes else None)}), {nombre(r.nb_non_ia)} « {NON_IA} » — "
        f"{nombre(len(r.ids_imm_ia))} ID imm « {cible} »",
    ] + _resume_ids(r)


def _resume_ids(r: RapportAudit) -> list[str]:
    if not r.par_ids:
        return []
    introuvables = r.ids_introuvables
    return [f"🎯 Audit limité à {nombre(r.nb_ids_demandes)} ID saisi(s)"
            + (f" — {nombre(len(introuvables))} introuvable(s)" if introuvables else "")]
