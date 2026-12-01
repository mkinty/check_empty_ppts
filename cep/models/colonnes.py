"""Colonnes lues dans l'onglet « Audit », et règle qui désigne les PPT à auditer.

Une ligne est **ciblée** (son PPT est audité) quand :

    CDP       == valeur_cible      (défaut : « IA BABAYAGA »)
    Auditeur  == valeur_cible

La comparaison **tient compte de la casse** : « IA Babayaga » ne compte pas. Seuls
les espaces en début et en fin de cellule sont ignorés (ils ne se voient pas).

Les en-têtes, eux, sont recherchés d'abord à l'identique, puis sans tenir compte
de la casse ni des espaces. Les fichiers audit ont deux colonnes « Auditeur »
(AI « Auditeur », AX « auditeur ») et deux « Audit » : c'est toujours la
**première** correspondance qui est retenue, en priorité celle écrite à l'identique
(cf. ``services.lecture_excel.resoudre``). Une lettre de colonne (« AI ») est
aussi acceptée.
"""

from __future__ import annotations

from dataclasses import dataclass

from ..constantes import NOM_ONGLET_AUDIT, PPT_FOLDER, VALEUR_CIBLE


@dataclass
class ColonnesCible:
    id_imm: str = "ID imm"
    id_erreur: str = "ID erreur"
    cdp: str = "CDP"
    auditeur: str = "Auditeur"
    analyse_log: str = "Analyse nombre de Logement"   # affichée, facultative
    valeur_cible: str = VALEUR_CIBLE
    ligne_entete: int = 1
    onglet: str = NOM_ONGLET_AUDIT
    dossier_ppt: str = PPT_FOLDER      # sous-dossier des PPT dans le dossier de la commune

    def est_ciblee(self, cdp: str, auditeur: str) -> bool:
        """Règle de ciblage : CDP et Auditeur égaux à la valeur cible, casse comprise."""
        cible = self.valeur_cible.strip()
        return bool(cible) and (cdp or "").strip() == cible and (auditeur or "").strip() == cible

    def libelle_regle(self) -> str:
        return f"« {self.cdp} » = « {self.valeur_cible} » ET « {self.auditeur} » = « {self.valeur_cible} » (casse comprise)"

    def to_dict(self) -> dict:
        return {
            "id_imm": self.id_imm, "id_erreur": self.id_erreur, "cdp": self.cdp,
            "auditeur": self.auditeur, "analyse_log": self.analyse_log, "valeur_cible": self.valeur_cible,
            "ligne_entete": self.ligne_entete, "onglet": self.onglet, "dossier_ppt": self.dossier_ppt,
        }

    @staticmethod
    def from_dict(data: dict | None) -> "ColonnesCible":
        defaut = ColonnesCible()
        data = data if isinstance(data, dict) else {}

        def lire(cle: str) -> str:
            valeur = data.get(cle)
            # « valeur_cible » : les espaces internes comptent, seuls ceux du bord sont retirés.
            return str(valeur).strip() if valeur is not None and str(valeur).strip() else getattr(defaut, cle)

        try:
            ligne = max(int(data.get("ligne_entete", defaut.ligne_entete)), 1)
        except (TypeError, ValueError):
            ligne = defaut.ligne_entete
        dossier = data.get("dossier_ppt", defaut.dossier_ppt)
        return ColonnesCible(
            id_imm=lire("id_imm"), id_erreur=lire("id_erreur"), cdp=lire("cdp"), auditeur=lire("auditeur"),
            analyse_log=lire("analyse_log"),
            valeur_cible=lire("valeur_cible"), ligne_entete=ligne, onglet=lire("onglet"),
            # Vide permis : les PPT sont alors cherchés directement dans le dossier de la commune.
            dossier_ppt=str(dossier).strip().strip("/\\") if dossier is not None else defaut.dossier_ppt,
        )
