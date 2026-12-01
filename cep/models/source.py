"""D'où viennent les fichiers audités : dossier local, ou SharePoint (cf. ``services.sharepoint``)."""

from __future__ import annotations

from dataclasses import dataclass

LOCAL, WEBDAV, API = "local", "webdav", "api"

_LIBELLES = {
    LOCAL: "Dossier local",
    API: "SharePoint — connexion par le navigateur",
    WEBDAV: "SharePoint — accès direct (WebDAV)",
}


@dataclass(frozen=True)
class SourceAudit:
    """Source d'un audit.

    ``racine`` est le dossier racine **tel que connecté** : dossier local, chemin
    WebDAV du dossier SharePoint, ou adresse https (mode ``api``). L'option
    « La Poste » n'en fait pas partie : elle insère ``DepLAPOSTE`` au moment de
    construire les chemins (cf. ``services.arborescence``).
    ``lien`` est l'adresse SharePoint du dossier racine (vide en local).
    """

    mode: str
    racine: str
    lien: str = ""
    diagnostic: str = ""   # pourquoi l'accès direct (WebDAV) n'a pas été retenu

    @property
    def sharepoint(self) -> bool:
        return self.mode != LOCAL

    @property
    def par_api(self) -> bool:
        return self.mode == API

    @property
    def libelle(self) -> str:
        return _LIBELLES.get(self.mode, self.mode)

    @property
    def affichage(self) -> str:
        """Ce que l'on montre comme « racine » : le lien SharePoint, sinon le dossier."""
        return self.lien or self.racine
