"""ID erreur et ID imm saisis par l'utilisateur, regroupés par commune.

Repris de complete_excel_files (``sna.services.identifiants``) et
d'audit_validation_finale (``avf.services.detection``) :

    ID erreur : ``<insee>_<numéro>``            13001_1   2A004_3
    ID imm    : ``ID-<insee><suite>``           ID-58006000005V   ID-2B030000006D
                ``IMB/<insee>/<…>/<…>``         IMB/04112/X/04L6  (identifiant ARCEP)

Le code INSEE donne la commune, donc le dossier ``<racine>/Dep<XX>/<insee>`` ; pour
un ``IMB/…``, c'est le segment entre le premier et le deuxième « / ».

Un ID imm peut porter l'INSEE d'une commune voisine de celle dont le fichier audit le
contient (cas réel : ID-0416600001L8 dans 04172) : la commune déduite d'un ID imm est
celle où l'outil le cherche en premier, pas une certitude.
"""

from __future__ import annotations

from collections.abc import Iterable
import re

_INSEE = r"(?:2[AB]\d{3}|\d{5})"
_MOTIF_ID = re.compile(rf"\b({_INSEE})_([A-Z0-9]+)\b")
_MOTIF_INSEE_SEUL = re.compile(rf"(?<![/\w]){_INSEE}(?![/\w])")   # pas l'INSEE d'un IMB/…/…
# « ID-<insee><suite> » ou « IMB/<insee>/<…>/<…> » (espaces tolérés autour des « / »).
_MOTIF_ID_IMM = re.compile(
    rf"(?<![0-9A-Z/])(?:ID-({_INSEE})[0-9A-Z]+|IMB\s*/\s*({_INSEE})(?:\s*/\s*[0-9A-Z]+){{1,3}})(?![0-9A-Z]|\s*/)"
)
_JETON = re.compile(r"[^\s,;|]+")


def normaliser_id(valeur) -> str:
    """Forme comparable d'un ID : espaces supprimés, majuscules."""
    if valeur is None:
        return ""
    return "".join(str(valeur).split()).upper()


# ── ID erreur ─────────────────────────────────────────────────────
def extraire_ids(texte: str) -> list[str]:
    ids = [f"{insee}_{numero}" for insee, numero in _MOTIF_ID.findall((texte or "").upper())]
    return list(dict.fromkeys(ids))


def codes_sans_id(texte: str) -> list[str]:
    """Codes INSEE saisis **sans** numéro d'erreur (ignorés, mais signalés)."""
    return list(dict.fromkeys(_MOTIF_INSEE_SEUL.findall((texte or "").upper())))


def insee_de(id_erreur: str) -> str:
    return normaliser_id(id_erreur).split("_", 1)[0]


def grouper_par_commune(ids: Iterable[str]) -> dict[str, list[str]]:
    groupes: dict[str, list[str]] = {}
    for identifiant in ids:
        cle = normaliser_id(identifiant)
        if not cle:
            continue
        liste = groupes.setdefault(insee_de(cle), [])
        if cle not in liste:
            liste.append(cle)
    return groupes


def groupes_depuis_texte(texte: str) -> dict[str, list[str]]:
    return grouper_par_commune(extraire_ids(texte))


# ── ID imm ────────────────────────────────────────────────────────
def extraire_ids_imm(texte: str) -> list[str]:
    """ID imm d'un texte libre, normalisés (majuscules, sans espace), sans doublon, dans l'ordre."""
    return list(dict.fromkeys(normaliser_id(m.group(0)) for m in _MOTIF_ID_IMM.finditer((texte or "").upper())))


def ids_imm_non_reconnus(texte: str) -> list[str]:
    """Valeurs qui ressemblent à un identifiant (lettres **et** chiffres, 6 caractères ou plus)
    mais sans code INSEE lisible (ex. ``SC-BAT-00LYL``) : leur commune ne peut pas être déduite."""
    reste = _MOTIF_ID_IMM.sub(" ", (texte or "").upper())
    jetons = (j for j in _JETON.findall(reste)
              if len(j) >= 6 and any(c.isdigit() for c in j) and any(c.isalpha() for c in j))
    return list(dict.fromkeys(jetons))


def insee_de_id_imm(id_imm: str) -> str:
    """Code INSEE d'un ID imm : les 5 caractères après « ID- » (``ID-2B030000006D`` → ``2B030``),
    ou le segment entre les deux premiers « / » (``IMB/04112/X/04L6`` → ``04112``)."""
    m = _MOTIF_ID_IMM.fullmatch(normaliser_id(id_imm))
    return (m.group(1) or m.group(2)) if m else ""


def grouper_ids_imm(ids: Iterable[str]) -> dict[str, list[str]]:
    groupes: dict[str, list[str]] = {}
    for i in ids:
        insee = insee_de_id_imm(i)
        if insee and i not in groupes.setdefault(insee, []):
            groupes[insee].append(i)
    return groupes
