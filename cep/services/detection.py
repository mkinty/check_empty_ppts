"""Communes à auditer : saisie, vérification, et audit restreint à des ID saisis.

Comme dans audit_validation_finale, l'utilisateur ne choisit **que des communes** :
les détecter toutes (``AccesFichiers.lister_communes``), ou renseigner des codes
INSEE ; le dossier ``Dep<XX>`` est déduit des deux premiers caractères du code.
Il peut aussi limiter l'audit à des **ID erreur** ou des **ID imm** collés : la
commune est déduite de chaque ID.

L'existence d'un dossier est testée par une fonction ``existe(code)`` fournie par
l'appelant (dossier local, ou arborescence SharePoint gardée en mémoire) : rien
ici ne dépend de la source.
"""

from __future__ import annotations

from collections.abc import Callable, Iterable
from dataclasses import dataclass, field
import re

from .acces import CommuneDetectee
from .identifiants import (
    codes_sans_id, extraire_ids_imm, groupes_depuis_texte, grouper_ids_imm, ids_imm_non_reconnus,
)

_SEPARATEURS = re.compile(r"[\s,;|]+")


def normaliser_commune(saisie: str) -> str:
    return "".join(str(saisie or "").split()).upper()


def parser_communes(texte: str) -> list[str]:
    """Codes communes saisis, normalisés, sans doublons, dans l'ordre."""
    codes = (normaliser_commune(m) for m in _SEPARATEURS.split(texte or ""))
    return list(dict.fromkeys(c for c in codes if c))


@dataclass
class VerificationCommunes:
    trouvees: list[CommuneDetectee] = field(default_factory=list)
    absentes: list[str] = field(default_factory=list)


def verifier_communes(codes: Iterable[str], existe: Callable[[str], bool],
                      dossier: Callable[[str], str] = lambda c: c) -> VerificationCommunes:
    resultat = VerificationCommunes()
    for code in dict.fromkeys(normaliser_commune(c) for c in codes if str(c).strip()):
        if existe(code):
            resultat.trouvees.append(CommuneDetectee(code, code[:2], dossier(code)))
        else:
            resultat.absentes.append(code)
    return resultat


@dataclass
class SaisieIds:
    """ID saisis, répartis par commune et confrontés aux dossiers existants."""

    groupes: dict[str, list[str]] = field(default_factory=dict)    # communes trouvées → ID
    absents: dict[str, list[str]] = field(default_factory=dict)    # communes sans dossier → ID
    codes_sans_id: list[str] = field(default_factory=list)
    non_reconnus: list[str] = field(default_factory=list)          # ID imm sans INSEE lisible
    trouvees: list[CommuneDetectee] = field(default_factory=list)

    @property
    def nb_ids(self) -> int:
        return sum(len(v) for v in self.groupes.values())

    @property
    def ids(self) -> list[str]:
        return [i for v in self.groupes.values() for i in v]


def grouper(texte_ou_ids, type_ids: str) -> dict[str, list[str]]:
    """``{commune: [ID]}`` d'un texte libre ou d'une liste d'ID."""
    texte = texte_ou_ids if isinstance(texte_ou_ids, str) else "\n".join(texte_ou_ids)
    if type_ids == "id_imm":
        return grouper_ids_imm(extraire_ids_imm(texte))
    return groupes_depuis_texte(texte)


def verifier_ids(texte: str, existe: Callable[[str], bool], type_ids: str = "id_erreur",
                 dossier: Callable[[str], str] = lambda c: c) -> SaisieIds:
    par_imm = type_ids == "id_imm"
    saisie = SaisieIds(codes_sans_id=[] if par_imm else codes_sans_id(texte or ""),
                       non_reconnus=ids_imm_non_reconnus(texte or "") if par_imm else [])
    groupes = grouper(texte or "", type_ids)
    verification = verifier_communes(list(groupes), existe, dossier)
    saisie.trouvees = verification.trouvees
    saisie.groupes = {c.code: groupes[c.code] for c in verification.trouvees}
    saisie.absents = {code: groupes[code] for code in verification.absentes}
    return saisie
