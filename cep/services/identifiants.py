"""ID erreur et ID imm saisis par l'utilisateur, regroupés par commune.

Repris de complete_excel_files (``sna.services.identifiants``) et
d'audit_validation_finale (``avf.services.detection``) :

    ID erreur : ``<insee>_<numéro>``            13001_1   2A004_3
    ID imm    : ``ID-<insee><suite>``           ID-58006000005V   ID-2B030000006D

Le code INSEE donne la commune, donc le dossier ``<racine>/Dep<XX>/<insee>``.
"""

from __future__ import annotations

from collections.abc import Iterable
import re

_INSEE = r"(?:2[AB]\d{3}|\d{5})"
_MOTIF_ID = re.compile(rf"\b({_INSEE})_([A-Z0-9]+)\b")
_MOTIF_INSEE_SEUL = re.compile(rf"\b{_INSEE}\b")
_MOTIF_ID_IMM = re.compile(rf"(?<![0-9A-Z])ID-({_INSEE})[0-9A-Z]+(?![0-9A-Z])")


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
    """ID imm d'un texte libre, en majuscules, sans doublon, dans l'ordre."""
    return list(dict.fromkeys(m.group(0) for m in _MOTIF_ID_IMM.finditer((texte or "").upper())))


def insee_de_id_imm(id_imm: str) -> str:
    """Les 5 caractères après « ID- » (``ID-2B030000006D`` → ``2B030``)."""
    m = _MOTIF_ID_IMM.fullmatch(normaliser_id(id_imm))
    return m.group(1) if m else ""


def grouper_ids_imm(ids: Iterable[str]) -> dict[str, list[str]]:
    groupes: dict[str, list[str]] = {}
    for i in ids:
        insee = insee_de_id_imm(i)
        if insee and i not in groupes.setdefault(insee, []):
            groupes[insee].append(i)
    return groupes
