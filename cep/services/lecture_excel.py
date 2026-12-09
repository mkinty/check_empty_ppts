"""Lecture de l'onglet « Audit » d'un fichier audit : lignes ciblées et toutes leurs cellules.

Un seul balayage du XML de la feuille (``services.lecture_rapide``, repris de
complete_excel_files) : toutes les cellules sont lues d'un coup, ce qui donne à la
fois les quatre colonnes utiles (ID imm, ID erreur, CDP, Auditeur) et la ligne
complète pour l'export. Une structure de classeur inattendue fait basculer sur
openpyxl en lecture seule — même résultat, plus lent.

**En-têtes en double.** Les fichiers audit ont deux colonnes « Auditeur »
(AI « Auditeur », renseignée ; AX « auditeur », vide) et deux « Audit ». Le
moteur de complete_excel_files, qui ignore la casse, retient la **dernière** —
la mauvaise ici. :func:`resoudre` retient la **première** colonne dont l'en-tête
est identique au libellé configuré, puis, à défaut, la première égale sans tenir
compte de la casse ni des espaces. Une lettre de colonne (« AI ») est acceptée.

Les quatre colonnes sont obligatoires : une colonne absente fait échouer la
commune (:class:`ColonneAbsente`) plutôt que d'annoncer « aucune ligne ciblée ».
"""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date, datetime, time, timedelta
import re
import warnings

from ..models.audit import NON_IA, LigneCible
from ..models.colonnes import ColonnesCible
from .lecture_rapide import LectureImpossible, _cellules, _lettre_colonne

warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

_LETTRES = re.compile(r"[A-Za-z]{1,2}")
_EPOQUE_EXCEL = datetime(1899, 12, 30)
_SERIE_MIN, _SERIE_MAX = 20_000, 80_000      # numéro de série Excel plausible pour une date


class ColonneAbsente(LookupError):
    """Une colonne obligatoire est absente de la ligne d'en-tête."""


class OngletIntrouvable(LookupError):
    """Aucun onglet « Audit » dans le classeur."""


@dataclass
class LigneLue:
    """Une ligne portant un ID imm ou un ID erreur (ciblée ou non : diagnostic des ID saisis)."""

    ligne: int
    id_imm: str
    id_erreur: str
    cdp: str
    auditeur: str
    analyse_log: str = ""


@dataclass
class LectureExcel:
    entetes: list[str] = field(default_factory=list)        # libellé de chaque colonne (doublons repérés)
    lignes: list[LigneLue] = field(default_factory=list)    # lignes portant un identifiant
    valeurs: dict[int, list[str]] = field(default_factory=dict)   # ligne → toutes ses cellules
    nb_lignes_lues: int = 0
    colonnes: dict[str, str] = field(default_factory=dict)  # clé → « libellé (lettre) » retenu
    mode: str = "rapide"

    def ciblees(self, colonnes: ColonnesCible) -> list[LigneCible]:
        return [
            LigneCible(ligne=l.ligne, id_imm=l.id_imm, id_erreur=l.id_erreur, cdp=l.cdp, auditeur=l.auditeur,
                       analyse_log=l.analyse_log,
                       valeurs=self.valeurs.get(l.ligne, []))
            for l in self.lignes if colonnes.est_ciblee(l.cdp, l.auditeur)
        ]

    def controlees(self, colonnes: ColonnesCible) -> list[LigneCible]:
        """Contrôle CDP / Auditeur seul : **toutes** les lignes portant un identifiant, avec leur
        état de traitement (« IA BABAYAGA » si CDP et Auditeur valent la valeur cible, casse
        comprise ; « NON IA » sinon)."""
        resultat = []
        for l in self.lignes:
            ia = colonnes.est_ciblee(l.cdp, l.auditeur)
            resultat.append(LigneCible(
                ligne=l.ligne, id_imm=l.id_imm, id_erreur=l.id_erreur, cdp=l.cdp, auditeur=l.auditeur,
                analyse_log=l.analyse_log, valeurs=self.valeurs.get(l.ligne, []),
                etat_traitement=colonnes.valeur_cible.strip() if ia else NON_IA, ia=ia,
                detail="" if ia else _raison_non_ia(l, colonnes)))
        return resultat


def _raison_non_ia(l: LigneLue, colonnes: ColonnesCible) -> str:
    cible = colonnes.valeur_cible.strip()
    ecarts = [f"{nom} « {valeur.strip()} »" if valeur.strip() else f"{nom} vide"
              for nom, valeur in ((colonnes.cdp, l.cdp or ""), (colonnes.auditeur, l.auditeur or ""))
              if valeur.strip() != cible]
    return " · ".join(ecarts)


def lire_fichier(chemin: str, colonnes: ColonnesCible) -> LectureExcel:
    """Lit l'onglet « Audit ».

    Raises:
        ColonneAbsente: ID imm, ID erreur, CDP ou Auditeur introuvable.
        OngletIntrouvable: aucun onglet du nom configuré.
    """
    try:
        cellules = _toutes_cellules_rapide(chemin, colonnes.onglet)
        mode = "rapide"
    except LectureImpossible as exc:
        if "introuvable" in str(exc) and "onglet" in str(exc):
            raise OngletIntrouvable(str(exc)) from None
        cellules = _toutes_cellules_openpyxl(chemin, colonnes.onglet)
        mode = "openpyxl"
    lecture = _assembler(cellules, colonnes)
    lecture.mode = mode
    return lecture


# ── Résolution des colonnes ───────────────────────────────────────
def normaliser(valeur) -> str:
    return "".join(str(valeur or "").split()).casefold()


def resoudre(reference: str, entetes: dict[int, str]) -> int | None:
    """Index de la colonne désignée : en-tête identique (le premier), sinon même en-tête à la
    casse et aux espaces près (le premier), sinon lettre de colonne (« AI »)."""
    ref = str(reference or "").strip()
    if not ref:
        return None
    ordre = sorted(entetes)
    for index in ordre:
        if entetes[index].strip() == ref:
            return index
    cible = normaliser(ref)
    for index in ordre:
        if normaliser(entetes[index]) == cible:
            return index
    if _LETTRES.fullmatch(ref) and ref.isupper():
        index = 0
        for c in ref:
            index = index * 26 + ord(c) - 64
        return index
    return None


# ── Assemblage ────────────────────────────────────────────────────
def _assembler(cellules: dict[int, dict[int, object]], colonnes: ColonnesCible) -> LectureExcel:
    entete = colonnes.ligne_entete
    entetes = {i: str(v).strip() for i, v in cellules.get(entete, {}).items() if v not in (None, "")}
    index = {}
    absentes = []
    for cle, libelle in (("id_imm", colonnes.id_imm), ("id_erreur", colonnes.id_erreur),
                         ("cdp", colonnes.cdp), ("auditeur", colonnes.auditeur)):
        i = resoudre(libelle, entetes)
        if i is None:
            absentes.append(f"« {libelle} »")
        index[cle] = i
    if absentes:
        pluriel = "s" if len(absentes) > 1 else ""
        raise ColonneAbsente(f"colonne{pluriel} {', '.join(absentes)} introuvable{pluriel} "
                             f"(ligne d'en-tête {entete} de l'onglet « {colonnes.onglet} »)")
    # Facultative : affichée dans le rapport, vide si la colonne n'existe pas.
    index["analyse_log"] = resoudre(colonnes.analyse_log, entetes)

    largeur = max([*entetes, *(i for i in index.values() if i)], default=0)
    noms = _libelles(entetes, largeur)
    lecture = LectureExcel(entetes=noms, colonnes={
        cle: f"{entetes.get(i, '')} ({_lettre_colonne(i)})" for cle, i in index.items() if i})

    derniere = entete
    for numero in sorted(n for n in cellules if n > entete):
        ligne = cellules[numero]
        if any(v not in (None, "") for v in ligne.values()):
            derniere = numero

        def lire(cle: str) -> str:
            return formater(ligne.get(index[cle])) if index[cle] else ""

        id_imm, id_erreur = lire("id_imm"), lire("id_erreur")
        if not id_imm and not id_erreur:
            continue
        lecture.lignes.append(LigneLue(numero, id_imm, id_erreur, lire("cdp"), lire("auditeur"),
                                       lire("analyse_log")))
        lecture.valeurs[numero] = [
            formater(ligne.get(i), en_date="date" in normaliser(noms[i - 1])) for i in range(1, largeur + 1)
        ]
    lecture.nb_lignes_lues = max(derniere - entete, 0)
    return lecture


def _libelles(entetes: dict[int, str], largeur: int) -> list[str]:
    """Libellé de chaque colonne 1..largeur ; un en-tête en double reçoit sa lettre : « auditeur (AX) »."""
    comptes: dict[str, int] = {}
    for nom in entetes.values():
        comptes[normaliser(nom)] = comptes.get(normaliser(nom), 0) + 1
    vus: set[str] = set()
    libelles = []
    for i in range(1, largeur + 1):
        nom = entetes.get(i, "")
        lettre = _lettre_colonne(i)
        if not nom:
            libelles.append(f"({lettre})")
        elif comptes[normaliser(nom)] > 1 and normaliser(nom) in vus:
            libelles.append(f"{nom} ({lettre})")
        else:
            libelles.append(nom)
        vus.add(normaliser(nom))
    return libelles


# ── Lecture des cellules ──────────────────────────────────────────
def _toutes_cellules_rapide(chemin: str, onglet: str) -> dict[int, dict[int, object]]:
    lignes: dict[int, dict[int, object]] = {}
    for numero, index, valeur in _cellules(chemin, colonne=None, nom_feuille=onglet):
        if valeur not in (None, ""):
            lignes.setdefault(numero, {})[index] = valeur
    return lignes


def _toutes_cellules_openpyxl(chemin: str, onglet: str) -> dict[int, dict[int, object]]:
    from openpyxl import load_workbook
    classeur = load_workbook(chemin, read_only=True, data_only=True)
    try:
        cible = normaliser(onglet)
        feuille = next((classeur[n] for n in classeur.sheetnames if normaliser(n) == cible), None)
        if feuille is None:
            raise OngletIntrouvable(f"onglet « {onglet} » introuvable (disponibles : "
                                    f"{', '.join(classeur.sheetnames)})")
        lignes: dict[int, dict[int, object]] = {}
        for numero, rangee in enumerate(feuille.iter_rows(values_only=True), start=1):
            valeurs = {i: v for i, v in enumerate(rangee, start=1) if v not in (None, "")}
            if valeurs:
                lignes[numero] = valeurs
        return lignes
    finally:
        classeur.close()


def formater(valeur, en_date: bool = False) -> str:
    """Valeur de cellule → texte (dates en JJ/MM/AAAA, « 12.0 » → « 12 »)."""
    if valeur is None:
        return ""
    if isinstance(valeur, datetime):
        return valeur.strftime("%d/%m/%Y" if valeur.time() == time() else "%d/%m/%Y %H:%M")
    if isinstance(valeur, date):
        return valeur.strftime("%d/%m/%Y")
    if isinstance(valeur, bool):
        return "VRAI" if valeur else "FAUX"
    if isinstance(valeur, float) and valeur.is_integer():
        return str(int(valeur))
    texte = str(valeur).strip()
    if en_date:
        try:
            serie = float(texte.replace(",", "."))
        except ValueError:
            serie = None
        if serie is not None and _SERIE_MIN <= serie <= _SERIE_MAX:
            return formater((_EPOQUE_EXCEL + timedelta(days=serie)).replace(microsecond=0))
    if texte.endswith(".0") and texte[:-2].lstrip("-").isdigit():
        return texte[:-2]
    return texte
