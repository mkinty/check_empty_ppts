"""Un PPT « cas d'analyse » contient-il une image ?

Un ``.pptx`` est une archive ZIP de documents XML. Une image placée sur une
diapositive y apparaît comme un ``<a:blip r:embed="rIdN">`` (image du cadre
``<p:pic>``, remplissage d'une forme ou fond de diapositive), dont la relation
``rIdN`` pointe vers un fichier de ``ppt/media/``. Seules les **diapositives**
sont lues : les logos des masques et des dispositions ne comptent pas.

Le piège : le modèle de bp_app (``pptx_template_vierge.pptx``) porte déjà un cadre
photo, rempli d'une image **entièrement blanche** (``image38.png``, 1168×385).
Un PPT généré sans photo a donc bien une image… vide. Une image est considérée
comme **vide** si :

    - c'est exactement l'image du modèle (empreinte MD5 connue) ;
    - ou elle est unie : une seule couleur (écart ≤ ``TOLERANCE`` par canal), ou
      entièrement transparente — lu avec Pillow quand il est installé.

Mesuré sur 7 706 PPT réels : 27 portent le cadre blanc du modèle, 7 679 une vraie
vue (satellite 256×76), aucun cas intermédiaire.

Verdict :

    AVEC_IMAGE  au moins une image non vide (ou une image liée, externe)
    VIERGE      aucune image, ou seulement des images vides
    ILLISIBLE   archive corrompue, aucune diapositive, ou format ``.ppt``

Une image que Pillow ne sait pas décoder (EMF, WMF, SVG…) compte comme une vraie
image : l'outil ne déclare jamais « vierge » un PPT qu'il n'a pas pu examiner.

``analyser_ppt`` accepte un chemin ou un objet fichier « seekable » : c'est ce qui
permet de lire un PPT SharePoint **par plages** (``services.lecture_distante``)
sans le télécharger en entier (2 Mo chacun, dont quelques Ko utiles).
"""

from __future__ import annotations

import hashlib
import io
import re
import posixpath
import zipfile

from ..models.audit import AnalysePpt, StatutPpt

# Image du cadre photo du modèle vierge de bp_app (templates/pptx_template_vierge.pptx).
EMPREINTES_VIDES = frozenset({"7e86d1b1cc14d7808cb7105aa85eddb8"})

# Écart maximal entre les valeurs extrêmes d'un canal pour qu'une image soit « unie »
# (compression JPEG : un aplat n'est jamais parfaitement constant).
TOLERANCE = 6

_DIAPO = re.compile(r"^ppt/slides/slide(\d+)\.xml$")
_BLIP = re.compile(rb'<a:blip\b[^>]*?\br:(embed|link)="([^"]+)"')
_RELATION = re.compile(rb"<Relationship\b([^>]*?)/?>")
_ATTRIBUT = re.compile(rb'(\w+)="([^"]*)"')

try:  # Pillow : facultatif, mais nécessaire pour reconnaître une image unie quelconque
    from PIL import Image
    Image.MAX_IMAGE_PIXELS = 80_000_000
    PILLOW = True
except ImportError:  # pragma: no cover
    Image = None
    PILLOW = False


def analyser_ppt(source) -> AnalysePpt:
    """Analyse un PPT (chemin, ou objet fichier binaire « seekable »)."""
    nom = source if isinstance(source, str) else getattr(source, "name", "")
    if isinstance(nom, str) and nom.lower().endswith(".ppt"):
        return AnalysePpt(StatutPpt.ILLISIBLE, "format .ppt (PowerPoint 97-2003) non lu : enregistrez-le en .pptx")
    try:
        with zipfile.ZipFile(source) as archive:
            return _analyser_archive(archive)
    except zipfile.BadZipFile:
        return AnalysePpt(StatutPpt.ILLISIBLE, "fichier PowerPoint illisible (archive corrompue)")
    except (KeyError, ValueError, EOFError) as exc:
        return AnalysePpt(StatutPpt.ILLISIBLE, f"fichier PowerPoint illisible ({exc})")


def _analyser_archive(archive: zipfile.ZipFile) -> AnalysePpt:
    noms = set(archive.namelist())
    diapos = sorted((n for n in noms if _DIAPO.match(n)), key=lambda n: int(_DIAPO.match(n).group(1)))
    if not diapos:
        return AnalysePpt(StatutPpt.ILLISIBLE, "aucune diapositive dans le fichier")

    nb_images = nb_vides = nb_reelles = 0
    vues: dict[str, bool] = {}        # média déjà examiné → vide ?
    for diapo in diapos:
        xml = archive.read(diapo)
        relations = _relations(archive, diapo, noms)
        for genre, rid in _BLIP.findall(xml):
            relation = relations.get(rid.decode())
            if relation is None:
                continue                                     # référence cassée : rien d'affiché
            nb_images += 1
            cible, externe = relation
            if genre == b"link" or externe:
                nb_reelles += 1                              # image liée : on ne peut pas la juger vide
                continue
            if cible not in vues:
                vues[cible] = cible not in noms or image_vide(archive.read(cible))
            if vues[cible]:
                nb_vides += 1
            else:
                nb_reelles += 1

    if nb_reelles:
        return AnalysePpt(StatutPpt.AVEC_IMAGE, f"{nb_reelles} image(s)", nb_images, nb_vides)
    if nb_images:
        return AnalysePpt(StatutPpt.VIERGE, "cadre photo vide (image unie du modèle)", nb_images, nb_vides)
    return AnalysePpt(StatutPpt.VIERGE, "aucune image sur la diapositive", 0, 0)


def _relations(archive: zipfile.ZipFile, diapo: str, noms: set[str]) -> dict[str, tuple[str, bool]]:
    """``{rId: (chemin du média dans l'archive, externe ?)}`` des relations d'une diapositive."""
    dossier, fichier = posixpath.split(diapo)
    chemin_rels = f"{dossier}/_rels/{fichier}.rels"
    if chemin_rels not in noms:
        return {}
    resultat = {}
    for attributs in _RELATION.findall(archive.read(chemin_rels)):
        a = {k.decode(): v.decode("utf-8", "replace") for k, v in _ATTRIBUT.findall(attributs)}
        if "Id" not in a or "Target" not in a:
            continue
        externe = a.get("TargetMode", "").lower() == "external"
        cible = a["Target"] if externe else _resoudre(dossier, a["Target"])
        resultat[a["Id"]] = (cible, externe)
    return resultat


def _resoudre(dossier: str, cible: str) -> str:
    if cible.startswith("/"):
        return cible.lstrip("/")
    return posixpath.normpath(posixpath.join(dossier, cible))


def image_vide(donnees: bytes) -> bool:
    """Vrai si l'image est celle du modèle vierge, unie, ou entièrement transparente."""
    if hashlib.md5(donnees).hexdigest() in EMPREINTES_VIDES:
        return True
    if not donnees:
        return True
    if not PILLOW:
        return False
    try:
        with Image.open(io.BytesIO(donnees)) as image:
            image.draft("RGB", (256, 256))          # JPEG : décodage réduit, bien plus rapide
            image = image.convert("RGBA")
            extremes = image.getextrema()
    except Exception:  # noqa: BLE001 — format non décodable (EMF, SVG…) : une vraie image
        return False
    if extremes[3][1] == 0:
        return True                                  # entièrement transparente
    return all(haut - bas <= TOLERANCE for bas, haut in extremes[:3])
