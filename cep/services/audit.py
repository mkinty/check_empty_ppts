"""Orchestration de l'audit : communes → lignes ciblées → PPT → :class:`RapportAudit`.

Pour chaque commune :

    1. fichier ``audit_*.xlsx`` (une copie de conflit est signalée) ;
    2. lignes de l'onglet « Audit » dont CDP et Auditeur valent « IA BABAYAGA » ;
    3. PPT de la commune (``analyse/``), listés une fois ;
    4. chaque ``cas_analyse_<ID erreur>.pptx`` concerné est lu **une seule fois**,
       même si plusieurs ID imm partagent cet ID erreur.

Les communes sont lues en parallèle (``paralleles``), et les PPT dans un second
groupe de threads (``paralleles_ppt``) : sur SharePoint, l'attente réseau domine.
``doit_arreter`` interrompt proprement entre deux communes / deux PPT. Les rappels
(``on_resultat``, ``on_progression``) sont appelés depuis les threads : l'interface
les repasse sur son propre fil.
"""

from __future__ import annotations

from collections.abc import Callable
from concurrent.futures import Future, ThreadPoolExecutor, as_completed
import time

from ..constantes import nom_ppt
from ..models.audit import (
    PAR_ID_IMM, AnalysePpt, AuditCommune, RapportAudit, StatutAudit, StatutPpt,
)
from ..models.colonnes import ColonnesCible
from ..models.source import SourceAudit
from . import sharepoint_rest as rest
from .acces import AccesFichiers
from .analyse_ppt import analyser_ppt
from .identifiants import normaliser_id
from .lecture_excel import ColonneAbsente, OngletIntrouvable, lire_fichier

TELECHARGEMENT_INTERDIT = "téléchargement interdit depuis cet appareil"


def auditer_communes(
    communes: list[str],
    source: SourceAudit,
    acces: AccesFichiers,
    colonnes: ColonnesCible,
    la_poste: bool = False,
    on_progression: Callable[[int, int, str], None] | None = None,
    on_resultat: Callable[[AuditCommune], None] | None = None,
    doit_arreter: Callable[[], bool] = lambda: False,
    paralleles: int = 4,
    paralleles_ppt: int = 8,
    ids: dict[str, list[str]] | None = None,
    type_ids: str = "id_erreur",
) -> RapportAudit:
    debut = time.perf_counter()
    rapport = RapportAudit(source=source, la_poste=la_poste, colonnes=colonnes,
                           par_ids=ids is not None, type_ids=type_ids)
    total = len(communes)
    resultats: dict[str, AuditCommune] = {}
    with ThreadPoolExecutor(max_workers=max(1, paralleles), thread_name_prefix="cep-commune") as pool, \
            ThreadPoolExecutor(max_workers=max(1, paralleles_ppt), thread_name_prefix="cep-ppt") as pool_ppt:
        taches: dict[Future, str] = {}
        for code in communes:
            voulus = None if ids is None else ids.get(code, [])
            taches[pool.submit(_auditer_si_pas_arrete, code, acces, colonnes, pool_ppt, voulus, type_ids,
                               doit_arreter)] = code
        fait = 0
        for tache in as_completed(taches):
            code = taches[tache]
            try:
                resultat = tache.result()
            except Exception as exc:  # noqa: BLE001 — filet : une commune ne fait pas échouer l'audit
                resultat = AuditCommune(code, code[:2], StatutAudit.ERREUR, message=f"erreur inattendue : {exc}")
            fait += 1
            if resultat is not None:
                resultats[code] = resultat
                if on_resultat:
                    on_resultat(resultat)
            if on_progression:
                on_progression(fait, total, code)
    rapport.communes = [resultats[c] for c in communes if c in resultats]
    rapport.duree = time.perf_counter() - debut
    return rapport


def _auditer_si_pas_arrete(code, acces, colonnes, pool_ppt, voulus, type_ids, doit_arreter):
    if doit_arreter():
        return None
    return auditer_commune(code, acces, colonnes, pool_ppt, voulus, type_ids, doit_arreter)


def auditer_commune(
    code: str,
    acces: AccesFichiers,
    colonnes: ColonnesCible,
    pool_ppt: ThreadPoolExecutor | None = None,
    voulus: list[str] | None = None,
    type_ids: str = "id_erreur",
    doit_arreter: Callable[[], bool] = lambda: False,
) -> AuditCommune:
    debut = time.perf_counter()
    c = AuditCommune(code, code[:2], ids_demandes=list(voulus or []))
    try:
        _lire_commune(c, acces, colonnes, pool_ppt, voulus, type_ids, doit_arreter)
    except rest.TelechargementInterdit as exc:
        c.statut, c.message = StatutAudit.ERREUR, f"{TELECHARGEMENT_INTERDIT} ({exc})"
    except rest.AuthentificationRequise as exc:
        c.statut, c.message = StatutAudit.ERREUR, f"session SharePoint expirée : reconnectez-vous ({exc})"
    c.duree = time.perf_counter() - debut
    return c


def _lire_commune(c, acces, colonnes, pool_ppt, voulus, type_ids, doit_arreter) -> None:
    fichier = acces.trouver_audit(c.commune)
    if fichier is None:
        c.statut = StatutAudit.INTROUVABLE
        c.message = f"aucun fichier audit_*.xlsx dans {acces.adresse(acces.dossier(c.commune))}"
        c.ids_introuvables = list(c.ids_demandes)
        return
    c.chemin = acces.adresse(fichier)
    for copie in acces.conflits(c.commune):
        c.avertissements.append(f"copie de conflit à côté du fichier audit : {copie}")

    try:
        lecture = lire_fichier(acces.lisible(fichier), colonnes)
    except (ColonneAbsente, OngletIntrouvable) as exc:
        c.statut, c.message = StatutAudit.ERREUR, str(exc)
        c.ids_introuvables = list(c.ids_demandes)
        return
    except (rest.TelechargementInterdit, rest.AuthentificationRequise):
        raise
    except Exception as exc:  # noqa: BLE001 — fichier corrompu, verrouillé…
        c.statut, c.message = StatutAudit.ERREUR, f"fichier audit illisible : {exc}"
        c.ids_introuvables = list(c.ids_demandes)
        return
    c.nb_lignes_lues = lecture.nb_lignes_lues
    c.entetes = lecture.entetes
    lignes = lecture.ciblees(colonnes)

    if voulus is not None:                         # audit limité à des ID saisis
        lignes = _restreindre(c, lecture, lignes, voulus, type_ids, colonnes)
    c.lignes = lignes
    if not lignes:
        return

    liste = acces.ppts(c.commune)
    c.dossier_ppt = liste.dossier
    par_ppt: dict[str, list] = {}
    for ligne in lignes:
        cle = normaliser_id(ligne.id_erreur)
        if not cle:
            ligne.statut = StatutPpt.SANS_ID
            ligne.detail = f"ligne sans « {colonnes.id_erreur} » : impossible de nommer son PPT"
            continue
        par_ppt.setdefault(cle, []).append(ligne)

    analyses: dict[str, Future | AnalysePpt] = {}
    for cle, groupe in par_ppt.items():
        nom = nom_ppt(groupe[0].id_erreur.replace(" ", ""))
        reference = liste.fichiers.get(nom.lower())
        if reference is None:
            analyses[cle] = AnalysePpt(StatutPpt.ABSENT, f"{nom} absent du dossier des PPT")
            continue
        for ligne in groupe:
            ligne.ppt = acces.adresse(reference)
            ligne.lien = acces.lien_ppt(reference)
        if pool_ppt is None:
            analyses[cle] = _analyser(acces, reference, doit_arreter)
        else:
            analyses[cle] = pool_ppt.submit(_analyser, acces, reference, doit_arreter)

    for cle, analyse in analyses.items():
        resultat = analyse.result() if isinstance(analyse, Future) else analyse
        for ligne in par_ppt[cle]:
            ligne.statut, ligne.detail = resultat.statut, resultat.detail


def _analyser(acces: AccesFichiers, reference: str, doit_arreter: Callable[[], bool]) -> AnalysePpt:
    if doit_arreter():
        return AnalysePpt(StatutPpt.ILLISIBLE, "audit arrêté avant la lecture de ce PPT")
    try:
        return analyser_ppt(acces.ouvrir_ppt(reference))
    except (rest.TelechargementInterdit, rest.AuthentificationRequise):
        raise
    except FileNotFoundError:
        return AnalysePpt(StatutPpt.ABSENT, "PPT introuvable au moment de sa lecture")
    except Exception as exc:  # noqa: BLE001 — réseau, verrou…
        return AnalysePpt(StatutPpt.ILLISIBLE, f"PPT non lu : {exc}")


def _restreindre(c: AuditCommune, lecture, lignes, voulus: list[str], type_ids: str, colonnes: ColonnesCible):
    """Garde les lignes ciblées des ID saisis ; signale les ID absents ou hors règle."""
    par_imm = type_ids == PAR_ID_IMM

    def cle(l) -> str:
        return normaliser_id(l.id_imm if par_imm else l.id_erreur)

    voulus_norm = {normaliser_id(i): i for i in voulus}
    gardees = [l for l in lignes if cle(l) in voulus_norm]
    trouves = {cle(l) for l in gardees}
    presents = {}
    for l in lecture.lignes:
        presents.setdefault(cle(l), l)
    hors_regle = []
    for norm, saisi in voulus_norm.items():
        if norm in trouves:
            continue
        ligne = presents.get(norm)
        if ligne is None:
            c.ids_introuvables.append(saisi)
        else:
            hors_regle.append(f"{saisi} (CDP « {ligne.cdp} », Auditeur « {ligne.auditeur} »)")
    if c.ids_introuvables:
        c.avertissements.append(f"{len(c.ids_introuvables)} ID saisi(s) absent(s) du fichier : "
                                + ", ".join(c.ids_introuvables[:10])
                                + ("…" if len(c.ids_introuvables) > 10 else ""))
    if hors_regle:
        c.avertissements.append(f"{len(hors_regle)} ID saisi(s) hors règle ({colonnes.libelle_regle()}) : "
                                + ", ".join(hors_regle[:6]) + ("…" if len(hors_regle) > 6 else ""))
    return gardees
