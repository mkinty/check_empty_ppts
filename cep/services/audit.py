"""Orchestration de l'audit : communes → lignes ciblées → PPT → :class:`RapportAudit`.

Pour chaque commune :

    1. fichier ``audit_*.xlsx`` (une copie de conflit est signalée) ;
    2. lignes de l'onglet « Audit » dont CDP et Auditeur valent « IA BABAYAGA » ;
    3. PPT de la commune (``analyse/``), listés une fois ;
    4. chaque ``cas_analyse_<ID erreur>.pptx`` concerné est lu **une seule fois**,
       même si plusieurs ID imm partagent cet ID erreur.

**Contrôle CDP / Auditeur seul** (``controle_seul``) : seules les étapes 1 et 2
sont faites, sur **toutes** les lignes portant un identifiant, qui reçoivent un
état de traitement (« IA BABAYAGA » / « NON IA ») ; aucun PPT n'est listé ni lu.

Les communes sont lues en parallèle (``paralleles``), et les PPT dans un second
groupe de threads (``paralleles_ppt``) : sur SharePoint, l'attente réseau domine.
``doit_arreter`` interrompt proprement entre deux communes / deux PPT. Les rappels
(``on_resultat``, ``on_progression``) sont appelés depuis les threads : l'interface
les repasse sur son propre fil.
"""

from __future__ import annotations

from collections.abc import Callable
from concurrent.futures import Future, ThreadPoolExecutor, as_completed
import threading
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
RESEAU_INDISPONIBLE = "non auditée : réseau indisponible"
SESSION_PERDUE = "non auditée : session SharePoint perdue"

# Coupure réseau : le serveur est sondé toutes les SONDE_S secondes, pendant ATTENTE_MAX_S au plus.
SONDE_S = 15
ATTENTE_MAX_S = 15 * 60


class GardeReseau:
    """Met l'audit en pause pendant une coupure réseau, au lieu d'échouer commune après commune.

    Une commune qui échoue faute de réseau signale la coupure ; les autres threads
    attendent alors que le serveur réponde de nouveau (un seul le sonde). Si la
    coupure dure plus de ``attente_max_s``, l'audit abandonne les communes
    restantes : elles sont marquées « non auditées » pour être relancées.
    """

    def __init__(self, sonder: Callable[[], bool], doit_arreter: Callable[[], bool] = lambda: False,
                 sonde_s: float = SONDE_S, attente_max_s: float = ATTENTE_MAX_S,
                 on_etat: Callable[[str], None] | None = None, horloge=time.monotonic):
        self._sonder, self._arret = sonder, doit_arreter
        self.sonde_s, self.attente_max_s = sonde_s, attente_max_s
        self.on_etat = on_etat
        self._horloge = horloge
        self._condition = threading.Condition()
        self._coupe = False
        self._sondeur = False
        self.abandon = False
        self.nb_coupures = 0
        self.session_perdue = ""            # raison, une fois la perte de session confirmée
        self._verrou_session = threading.Lock()

    def session_ok(self, valide: Callable[[], bool], raison: str) -> bool:
        """Après un échec d'authentification : la session est-elle encore valide ?

        Une seule vérification à la fois. Perte confirmée : toutes les communes restantes sont
        marquées « non auditées — à relancer » sans rien demander au serveur, au lieu de
        3 000 échecs « session expirée » d'affilée."""
        with self._verrou_session:
            if self.session_perdue:
                return False
            if valide():
                return True
            self.session_perdue = raison or "session expirée"
        with self._condition:
            self._condition.notify_all()
        if self.on_etat:
            self.on_etat("session")
        return False

    def signaler_coupure(self) -> None:
        with self._condition:
            if self._coupe or self.abandon:
                return
            self._coupe = True
            self.nb_coupures += 1
        if self.on_etat:
            self.on_etat("coupure")

    def disponible(self) -> bool:
        """Attend la fin d'une coupure en cours. ``False`` : abandon (ou arrêt demandé)."""
        with self._condition:
            if not self._coupe:
                return not self.abandon
            if self._sondeur:
                while self._coupe and not self.abandon and not self._arret():
                    self._condition.wait(timeout=1)
                return not self._coupe and not self.abandon
            self._sondeur = True
        retabli = False
        try:
            fin = self._horloge() + self.attente_max_s
            while not self._arret():
                if self._sonder():
                    retabli = True
                    break
                if self._horloge() >= fin:
                    break
                self._attendre(self.sonde_s)
        finally:
            with self._condition:
                self._sondeur = False
                if retabli:
                    self._coupe = False
                elif not self._arret():
                    self.abandon = True
                self._condition.notify_all()
        if self.on_etat:
            self.on_etat("retabli" if retabli else ("abandon" if self.abandon else "arret"))
        return retabli

    def _attendre(self, secondes: float) -> None:
        fin = self._horloge() + secondes
        while not self._arret() and self._horloge() < fin:
            time.sleep(min(1.0, max(fin - self._horloge(), 0.01)))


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
    garde: GardeReseau | None = None,
    controle_seul: bool = False,
) -> RapportAudit:
    debut = time.perf_counter()
    rapport = RapportAudit(source=source, la_poste=la_poste, colonnes=colonnes,
                           par_ids=ids is not None, type_ids=type_ids, controle_seul=controle_seul)
    total = len(communes)
    if garde is None:
        garde = GardeReseau(getattr(acces, "sonder", lambda: True), doit_arreter)
    resultats: dict[str, AuditCommune] = {}
    with ThreadPoolExecutor(max_workers=max(1, paralleles), thread_name_prefix="cep-commune") as pool, \
            ThreadPoolExecutor(max_workers=max(1, paralleles_ppt), thread_name_prefix="cep-ppt") as pool_ppt:
        taches: dict[Future, str] = {}
        for code in communes:
            voulus = None if ids is None else ids.get(code, [])
            taches[pool.submit(_auditer_si_pas_arrete, code, acces, colonnes, pool_ppt, voulus, type_ids,
                               doit_arreter, garde, controle_seul)] = code
        fait = 0
        for tache in as_completed(taches):
            code = taches[tache]
            try:
                resultat = tache.result()
            except Exception as exc:  # noqa: BLE001 — filet : une commune ne fait pas échouer l'audit
                resultat = AuditCommune(code, code[:2], StatutAudit.ERREUR, message=f"erreur inattendue : {exc}",
                                        controle_seul=controle_seul)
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


def _auditer_si_pas_arrete(code, acces, colonnes, pool_ppt, voulus, type_ids, doit_arreter, garde,
                           controle_seul=False):
    """Audite une commune ; pendant une coupure réseau, attend son retour puis recommence."""
    while True:
        if doit_arreter():
            return None
        if garde.session_perdue:
            return _non_auditee(code, voulus, garde.session_perdue, controle_seul, SESSION_PERDUE)
        if not garde.disponible():
            if doit_arreter():
                return None
            return _non_auditee(code, voulus, "coupure réseau trop longue, audit abandonné", controle_seul)
        resultat = auditer_commune(code, acces, colonnes, pool_ppt, voulus, type_ids, doit_arreter,
                                   controle_seul)
        if resultat.session_expiree:
            # Droits insuffisants sur ce seul dossier, ou session perdue pour tout l'audit ?
            if garde.session_ok(getattr(acces, "session_valide", lambda: True), resultat.message):
                return resultat
            return _non_auditee(code, voulus, garde.session_perdue, controle_seul, SESSION_PERDUE)
        if not resultat.reseau:
            return resultat
        garde.signaler_coupure()                # puis nouvel essai une fois le réseau revenu


def _non_auditee(code: str, voulus, raison: str, controle_seul: bool = False,
                 prefixe: str = RESEAU_INDISPONIBLE) -> AuditCommune:
    return AuditCommune(code, code[:2], StatutAudit.ERREUR, ids_demandes=list(voulus or []),
                        message=f"{prefixe} ({raison}) — à relancer", reseau=True,
                        controle_seul=controle_seul)


def auditer_commune(
    code: str,
    acces: AccesFichiers,
    colonnes: ColonnesCible,
    pool_ppt: ThreadPoolExecutor | None = None,
    voulus: list[str] | None = None,
    type_ids: str = "id_erreur",
    doit_arreter: Callable[[], bool] = lambda: False,
    controle_seul: bool = False,
) -> AuditCommune:
    debut = time.perf_counter()
    c = AuditCommune(code, code[:2], ids_demandes=list(voulus or []), controle_seul=controle_seul)
    try:
        _lire_commune(c, acces, colonnes, pool_ppt, voulus, type_ids, doit_arreter)
    except rest.TelechargementInterdit as exc:
        c.statut, c.message = StatutAudit.ERREUR, f"{TELECHARGEMENT_INTERDIT} ({exc})"
    except rest.AuthentificationRequise as exc:
        c.statut, c.message = StatutAudit.ERREUR, f"session SharePoint expirée : reconnectez-vous ({exc})"
        c.session_expiree = True
    except rest.ReseauIndisponible as exc:
        c = _non_auditee(code, voulus, str(exc), controle_seul)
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
    except (rest.TelechargementInterdit, rest.AuthentificationRequise, rest.ReseauIndisponible):
        raise
    except Exception as exc:  # noqa: BLE001 — fichier corrompu, verrouillé…
        c.statut, c.message = StatutAudit.ERREUR, f"fichier audit illisible : {exc}"
        c.ids_introuvables = list(c.ids_demandes)
        return
    c.nb_lignes_lues = lecture.nb_lignes_lues
    c.entetes = lecture.entetes
    lignes = lecture.controlees(colonnes) if c.controle_seul else lecture.ciblees(colonnes)

    if voulus is not None:                         # audit limité à des ID saisis
        lignes = _restreindre(c, lecture, lignes, voulus, type_ids, colonnes)
    c.lignes = lignes
    if not lignes or c.controle_seul:              # contrôle CDP / Auditeur seul : aucun PPT lu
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

    erreur = None
    resultats: dict[str, AnalysePpt] = {}
    for cle, analyse in analyses.items():          # tout attendre, même après une erreur
        try:
            resultats[cle] = analyse.result() if isinstance(analyse, Future) else analyse
        except Exception as exc:  # noqa: BLE001 — relancée ci-dessous
            erreur = erreur or exc
    if erreur is not None:
        raise erreur
    for cle, resultat in resultats.items():
        for ligne in par_ppt[cle]:
            ligne.statut, ligne.detail = resultat.statut, resultat.detail


def _analyser(acces: AccesFichiers, reference: str, doit_arreter: Callable[[], bool]) -> AnalysePpt:
    if doit_arreter():
        return AnalysePpt(StatutPpt.ILLISIBLE, "audit arrêté avant la lecture de ce PPT")
    try:
        return analyser_ppt(acces.ouvrir_ppt(reference))
    except (rest.TelechargementInterdit, rest.AuthentificationRequise, rest.ReseauIndisponible):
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
                                + ("…" if len(c.ids_introuvables) > 10 else "")
                                + (" — un ID imm peut figurer dans le fichier d'une commune voisine "
                                   "(son code INSEE n'est pas toujours celui du dossier)" if par_imm else ""))
    if hors_regle:
        c.avertissements.append(f"{len(hors_regle)} ID saisi(s) hors règle ({colonnes.libelle_regle()}) : "
                                + ", ".join(hors_regle[:6]) + ("…" if len(hors_regle) > 6 else ""))
    return gardees
