"""Exports tableur : classeur Excel (4 onglets) et CSV des PPT vierges.

Une ligne exportée = une ligne ciblée du fichier audit (un ID imm), avec :

    Dép. · Commune · ID imm · ID erreur · Ligne · Analyse nombre de Logement · CDP · Auditeur · Statut PPT ·
    Détail · Lien PPT · Fichier audit   +   **toutes les colonnes du fichier audit**

Les colonnes du fichier audit sont réunies par libellé d'en-tête, dans l'ordre de
première apparition (deux communes aux colonnes différentes restent alignées).
Un en-tête en double porte sa lettre : « auditeur (AX) ».

Onglets du classeur :

    Synthèse          source, règle, indicateurs, répartition des statuts
    PPT vierges       les lignes dont le PPT est sans image — toutes les colonnes
    Lignes auditées   toutes les lignes ciblées, quel que soit le statut
    Communes          une ligne par commune

Le CSV (« ; », UTF-8 avec BOM : il s'ouvre directement dans Excel, accents
compris) reprend l'onglet « PPT vierges ».

**Contrôle CDP / Auditeur seul** : la colonne « Statut PPT » devient « État de
traitement » (« IA BABAYAGA » / « NON IA »), sans Détail ni Lien PPT ; l'onglet
principal (et le CSV) contient les lignes « IA BABAYAGA » avec **toutes les colonnes**
du fichier audit, l'onglet « Toutes les lignes » chaque ligne contrôlée.
"""

from __future__ import annotations

import csv
import io

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from ..models.audit import NON_IA, AuditCommune, LigneCible, RapportAudit, StatutPpt
from . import presentation as p

VIERGES, TOUTES = "vierges", "toutes"

ENTETES_FIXES = ["Dép.", "Commune", "ID imm", "ID erreur", "Ligne", "Analyse nombre de Logement", "CDP", "Auditeur", "Statut PPT",
                 "Détail", "Lien PPT", "Fichier audit"]
ETAT_TRAITEMENT = "État de traitement"
ENTETES_CONTROLE = ["Dép.", "Commune", "ID imm", "ID erreur", "Ligne", "Analyse nombre de Logement", "CDP", "Auditeur",
                    ETAT_TRAITEMENT, "Fichier audit"]

_COULEURS = {
    StatutPpt.AVEC_IMAGE: "C6EFCE",
    StatutPpt.VIERGE: "FFEB9C",
    StatutPpt.ABSENT: "FFC7CE",
    StatutPpt.ILLISIBLE: "FFC7CE",
    StatutPpt.SANS_ID: "EDEDED",
}
_COULEURS_ETAT = {True: "C6EFCE", False: "EDEDED"}      # IA BABAYAGA / NON IA
_ENTETE = PatternFill("solid", fgColor="1F3864")


def selection(rapport: RapportAudit, categorie: str = VIERGES) -> list[tuple[AuditCommune, LigneCible]]:
    """``VIERGES`` : lignes de l'export principal (PPT vierges, ou « IA BABAYAGA » en contrôle seul)."""
    return [(c, l) for c, l in rapport.lignes if categorie == TOUTES or c.a_exporter(l)]


def colonnes_fichier(lignes: list[tuple[AuditCommune, LigneCible]]) -> list[str]:
    """Union ordonnée des en-têtes des fichiers audit concernés."""
    vus: dict[str, None] = {}
    for c, _ in lignes:
        for nom in c.entetes:
            vus.setdefault(nom, None)
    return list(vus)


def entetes_fixes(rapport: RapportAudit) -> list[str]:
    return ENTETES_CONTROLE if rapport.controle_seul else ENTETES_FIXES


def tableau(rapport: RapportAudit, categorie: str = VIERGES,
            avec_fichier: bool = True) -> tuple[list[str], list[list[str]], list]:
    """``(en-têtes, lignes, statuts)`` de l'export (statut : ``StatutPpt``, ou ``ia`` en contrôle seul)."""
    lignes = selection(rapport, categorie)
    fichier = colonnes_fichier(lignes) if avec_fichier else []
    entetes = entetes_fixes(rapport) + fichier
    rangees, statuts = [], []
    for c, l in lignes:
        if rapport.controle_seul:
            rangee = [f"Dep{c.departement}", c.commune, l.id_imm, l.id_erreur, l.ligne, l.analyse_log, l.cdp,
                      l.auditeur, l.etat_traitement, c.chemin]
        else:
            rangee = [f"Dep{c.departement}", c.commune, l.id_imm, l.id_erreur, l.ligne, l.analyse_log, l.cdp,
                      l.auditeur, p.etat_ppt(l).libelle, l.detail, l.lien or l.ppt, c.chemin]
        if fichier:
            valeurs = dict(zip(c.entetes, l.valeurs))
            rangee += [valeurs.get(nom, "") for nom in fichier]
        rangees.append(rangee)
        statuts.append(l.ia if rapport.controle_seul else l.statut)
    return entetes, rangees, statuts


def generer_csv(rapport: RapportAudit, categorie: str = VIERGES) -> str:
    entetes, rangees, _ = tableau(rapport, categorie)
    tampon = io.StringIO()
    ecrivain = csv.writer(tampon, delimiter=";", lineterminator="\r\n")
    ecrivain.writerow(entetes)
    ecrivain.writerows(rangees)
    return tampon.getvalue()


def generer_xlsx(rapport: RapportAudit) -> Workbook:
    classeur = Workbook()
    if rapport.controle_seul:
        _synthese_controle(classeur.active, rapport)
        _lignes(classeur.create_sheet(_nom_onglet(rapport.colonnes.valeur_cible)), rapport, VIERGES, True)
        _lignes(classeur.create_sheet("Toutes les lignes"), rapport, TOUTES, False)
        _communes_controle(classeur.create_sheet("Communes"), rapport)
        return classeur
    _synthese(classeur.active, rapport)
    _lignes(classeur.create_sheet("PPT vierges"), rapport, VIERGES, True)
    _lignes(classeur.create_sheet("Lignes auditées"), rapport, TOUTES, False)
    _communes(classeur.create_sheet("Communes"), rapport)
    return classeur


# ── Onglets ───────────────────────────────────────────────────────
def _synthese(ws, r: RapportAudit) -> None:
    ws.title = "Synthèse"
    ws["A1"] = "Audit des PPT — avec image ou vierges"
    ws["A1"].font = Font(bold=True, size=14)
    infos = [
        ("Date", f"{r.date:%d/%m/%Y %H:%M}"),
        ("Durée", p.duree(r.duree)),
        ("Source", r.libelle_source),
        ("Dossier racine", r.racine),
        ("Règle de ciblage", r.colonnes.libelle_regle()),
        ("PPT", f"<commune>/{r.colonnes.dossier_ppt or '.'}/cas_analyse_<ID erreur>.pptx"),
    ]
    if r.par_ids:
        infos.append(("Périmètre", f"{r.nb_ids_demandes} ID saisi(s), {len(r.ids_introuvables)} introuvable(s)"))
    rang = 3
    for cle, valeur in infos:
        ws.cell(rang, 1, cle).font = Font(bold=True)
        ws.cell(rang, 2, valeur)
        rang += 1
    rang += 1
    ws.cell(rang, 1, "Indicateur").font = Font(bold=True, color="FFFFFF")
    ws.cell(rang, 2, "Nombre").font = Font(bold=True, color="FFFFFF")
    ws.cell(rang, 3, "Part des lignes").font = Font(bold=True, color="FFFFFF")
    for col in (1, 2, 3):
        ws.cell(rang, col).fill = _ENTETE
    total = r.nb_lignes
    indicateurs = [
        ("Communes auditées", r.nb_communes, None),
        ("Communes avec PPT vierge(s)", len(r.communes_avec_vierges), None),
        ("Communes en échec", len(r.en_echec), None),
        (f"Lignes « {r.colonnes.valeur_cible} »", total, None),
        ("🖼️ Avec image", r.nb_avec_image, _part(r.nb_avec_image, total)),
        ("⬜ Sans image (vierge)", r.nb_vierges, _part(r.nb_vierges, total)),
        ("❓ PPT introuvable", r.nb(StatutPpt.ABSENT), _part(r.nb(StatutPpt.ABSENT), total)),
        ("❌ PPT illisible", r.nb(StatutPpt.ILLISIBLE), _part(r.nb(StatutPpt.ILLISIBLE), total)),
        ("∅ Sans ID erreur", r.nb(StatutPpt.SANS_ID), _part(r.nb(StatutPpt.SANS_ID), total)),
        ("PPT distincts contrôlés", r.nb_ppts, None),
        ("PPT distincts vierges", r.nb_ppts_vierges, None),
        ("ID imm avec PPT vierge", len(r.ids_imm_vierges), None),
    ]
    for libelle, n, part in indicateurs:
        rang += 1
        ws.cell(rang, 1, libelle)
        ws.cell(rang, 2, n)
        if part is not None:
            ws.cell(rang, 3, part).number_format = "0.0%"
    _largeurs(ws, [34, 90, 16])


def _lignes(ws, r: RapportAudit, categorie: str, avec_fichier: bool) -> None:
    entetes, rangees, statuts = tableau(r, categorie, avec_fichier)
    fixes = entetes_fixes(r)
    ws.append(entetes)
    if r.controle_seul:
        colonne_statut, colonne_lien, couleurs = fixes.index(ETAT_TRAITEMENT) + 1, None, _COULEURS_ETAT
        largeurs = [8, 9, 18, 13, 7, 22, 14, 14, 18, 40]
    else:
        colonne_statut, colonne_lien, couleurs = fixes.index("Statut PPT") + 1, fixes.index("Lien PPT") + 1, _COULEURS
        largeurs = [8, 9, 18, 13, 7, 22, 14, 14, 20, 34, 40, 40]
    remplissages = {cle: PatternFill("solid", fgColor=couleur) for cle, couleur in couleurs.items()}
    for rangee, statut in zip(rangees, statuts):
        ws.append(rangee)
        ws.cell(ws.max_row, colonne_statut).fill = remplissages[statut]
        if colonne_lien is None:
            continue
        lien = ws.cell(ws.max_row, colonne_lien)
        if str(lien.value or "").startswith(("http://", "https://")):
            lien.hyperlink = lien.value
            lien.font = Font(color="0563C1", underline="single")
    _tableau(ws, largeurs + [16] * (len(entetes) - len(fixes)))


def _nom_onglet(texte: str) -> str:
    """Nom d'onglet Excel valide (31 caractères, sans ``[]:*?/\\``)."""
    propre = "".join(ch for ch in texte if ch not in '[]:*?/\\').strip()[:31]
    return propre or "Lignes IA"


def _synthese_controle(ws, r: RapportAudit) -> None:
    ws.title = "Synthèse"
    ws["A1"] = "Contrôle CDP / Auditeur (PPT non lus)"
    ws["A1"].font = Font(bold=True, size=14)
    cible = r.colonnes.valeur_cible
    infos = [
        ("Date", f"{r.date:%d/%m/%Y %H:%M}"),
        ("Durée", p.duree(r.duree)),
        ("Source", r.libelle_source),
        ("Dossier racine", r.racine),
        ("État de traitement", f"« {cible} » si {r.colonnes.libelle_regle()} ; « {NON_IA} » sinon"),
    ]
    if r.par_ids:
        infos.append(("Périmètre", f"{r.nb_ids_demandes} ID saisi(s), {len(r.ids_introuvables)} introuvable(s)"))
    rang = 3
    for cle, valeur in infos:
        ws.cell(rang, 1, cle).font = Font(bold=True)
        ws.cell(rang, 2, valeur)
        rang += 1
    rang += 1
    for col, texte in enumerate(("Indicateur", "Nombre", "Part des lignes"), start=1):
        ws.cell(rang, col, texte).font = Font(bold=True, color="FFFFFF")
        ws.cell(rang, col).fill = _ENTETE
    total = r.nb_lignes
    indicateurs = [
        ("Communes contrôlées", r.nb_communes, None),
        (f"Communes avec ligne(s) « {cible} »", len(r.communes_avec_ia), None),
        ("Communes en échec", len(r.en_echec), None),
        ("Lignes contrôlées", total, None),
        (f"🤖 « {cible} »", r.nb_ia, _part(r.nb_ia, total)),
        (f"👤 « {NON_IA} »", r.nb_non_ia, _part(r.nb_non_ia, total)),
        (f"ID imm « {cible} »", len(r.ids_imm_ia), None),
    ]
    for libelle, n, part in indicateurs:
        rang += 1
        ws.cell(rang, 1, libelle)
        ws.cell(rang, 2, n)
        if part is not None:
            ws.cell(rang, 3, part).number_format = "0.0%"
    _largeurs(ws, [34, 90, 16])


def _communes_controle(ws, r: RapportAudit) -> None:
    cible = r.colonnes.valeur_cible
    ws.append(["Dép.", "Commune", "État", "Lignes", cible, NON_IA, "Message", "Avertissements", "Fichier audit"])
    for c in r.communes:
        ws.append([f"Dep{c.departement}", c.commune, p.etat(c).texte, c.nb_lignes, c.nb_ia, c.nb_non_ia,
                   c.message, " | ".join(c.avertissements), c.chemin])
    _tableau(ws, [8, 9, 26, 10, 14, 10, 40, 40, 50])


def _communes(ws, r: RapportAudit) -> None:
    ws.append(["Dép.", "Commune", "État", "Lignes ciblées", "PPT distincts", "Avec image", "Vierges",
               "Introuvables / illisibles", "Message", "Avertissements", "Fichier audit", "Dossier des PPT"])
    for c in r.communes:
        ws.append([f"Dep{c.departement}", c.commune, p.etat(c).texte, c.nb_lignes, c.nb_ppts, c.nb_avec_image,
                   c.nb_vierges, c.nb_manquants, c.message, " | ".join(c.avertissements), c.chemin, c.dossier_ppt])
    _tableau(ws, [8, 9, 22, 13, 12, 11, 9, 14, 40, 40, 50, 50])


def _tableau(ws, largeurs: list[int]) -> None:
    for cellule in ws[1]:
        cellule.font = Font(bold=True, color="FFFFFF")
        cellule.fill = _ENTETE
        cellule.alignment = Alignment(vertical="center", wrap_text=True)
    ws.freeze_panes = "A2"
    if ws.max_row > 1:
        ws.auto_filter.ref = f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"
    _largeurs(ws, largeurs)


def _largeurs(ws, largeurs: list[int]) -> None:
    for i, largeur in enumerate(largeurs, start=1):
        ws.column_dimensions[get_column_letter(i)].width = largeur


def _part(n: int, total: int) -> float | None:
    return n / total if total else None
