"""Lire un fichier SharePoint **par plages** (en-tête HTTP ``Range``), sans le télécharger.

Chaque PPT pèse environ 2,1 Mo (le modèle embarque tous ses masques), mais
savoir s'il contient une image ne demande que quelques Ko : la fin de l'archive
ZIP (répertoire central), le XML de la diapositive et l'image du cadre. Pour des
milliers de PPT, c'est la différence entre quelques minutes et plusieurs
gigaoctets téléchargés.

:class:`FichierParPlages` se comporte comme un fichier binaire « seekable » :
``zipfile`` s'en sert directement. Les octets sont demandés par blocs alignés de
64 Ko, gardés en mémoire. Dans un PPT produit par bp_app, la diapositive est au
début de l'archive et la photo à la fin : deux requêtes suffisent en général.

Si le serveur ignore ``Range`` (réponse complète), le contenu reçu est utilisé
tel quel : jamais d'échec à cause de cette optimisation.
"""

from __future__ import annotations

from collections.abc import Callable
import io
import re

BLOC = 64 * 1024
_CONTENT_RANGE = re.compile(r"bytes\s+(\d+)-(\d+)/(\d+|\*)", re.I)

# lire(entête Range ou None) → (corps, en-têtes de réponse)
Lecteur = Callable[[str | None], tuple[bytes, dict]]


def ouvrir(lire: Lecteur, nom: str = "", bloc: int = BLOC) -> io.IOBase:
    """Objet fichier lisible par ``zipfile`` : par plages si possible, sinon contenu complet."""
    corps, entetes = lire(f"bytes=-{bloc}")
    plage = _plage(entetes)
    if plage is None:                      # serveur sans « Range » : tout le fichier est arrivé
        fichier = io.BytesIO(corps)
        fichier.name = nom
        return fichier
    debut, _fin, total = plage
    if debut == 0 and len(corps) >= total:
        fichier = io.BytesIO(corps[:total])
        fichier.name = nom
        return fichier
    return FichierParPlages(lire, total, {debut: corps}, nom=nom, bloc=bloc)


def _plage(entetes: dict) -> tuple[int, int, int] | None:
    valeur = next((v for k, v in entetes.items() if k.lower() == "content-range"), "")
    m = _CONTENT_RANGE.search(valeur or "")
    if not m or m.group(3) == "*":
        return None
    return int(m.group(1)), int(m.group(2)), int(m.group(3))


class FichierParPlages(io.RawIOBase):
    """Fichier distant lu à la demande, par blocs gardés en mémoire."""

    def __init__(self, lire: Lecteur, taille: int, segments: dict[int, bytes] | None = None,
                 nom: str = "", bloc: int = BLOC):
        super().__init__()
        self._lire = lire
        self.taille = taille
        self.name = nom
        self.bloc = bloc
        self._segments: dict[int, bytes] = dict(segments or {})
        self._position = 0
        self.nb_requetes = 1 if segments else 0
        self.octets_lus = sum(len(s) for s in self._segments.values())

    # ── Interface fichier ─────────────────────────────────────────
    def readable(self) -> bool:
        return True

    def seekable(self) -> bool:
        return True

    def tell(self) -> int:
        return self._position

    def seek(self, decalage: int, origine: int = io.SEEK_SET) -> int:
        if origine == io.SEEK_SET:
            position = decalage
        elif origine == io.SEEK_CUR:
            position = self._position + decalage
        elif origine == io.SEEK_END:
            position = self.taille + decalage
        else:
            raise ValueError(f"origine invalide : {origine}")
        if position < 0:
            raise ValueError("position négative")
        self._position = position
        return position

    def readinto(self, tampon) -> int:
        n = min(len(tampon), max(self.taille - self._position, 0))
        if n <= 0:
            return 0
        donnees = self._octets(self._position, self._position + n)
        tampon[:n] = donnees
        self._position += n
        return n

    # ── Cache par segments ────────────────────────────────────────
    def _octets(self, debut: int, fin: int) -> bytes:
        for depart, contenu in self._segments.items():
            if depart <= debut and fin <= depart + len(contenu):
                return contenu[debut - depart:fin - depart]
        a = (debut // self.bloc) * self.bloc
        b = min(-(-fin // self.bloc) * self.bloc, self.taille)
        corps, entetes = self._lire(f"bytes={a}-{b - 1}")
        self.nb_requetes += 1
        plage = _plage(entetes)
        if plage is None:                          # le serveur a renvoyé tout le fichier
            a, corps = 0, corps
        else:
            a = plage[0]
        self.octets_lus += len(corps)
        self._segments[a] = corps
        if not (a <= debut and fin <= a + len(corps)):
            raise OSError(f"plage {debut}-{fin} non reçue du serveur")
        return corps[debut - a:fin - a]
