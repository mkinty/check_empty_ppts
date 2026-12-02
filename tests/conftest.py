"""Fichiers de test générés : PPT (avec image, cadre vide, sans image…) et fichiers audit.

Les PPT reproduisent la structure de ceux de bp_app : une diapositive, un cadre
``<p:pic>`` dont l'image est soit la photo, soit l'image blanche du modèle.
"""

from __future__ import annotations

import io
import os
import random
import zipfile

from openpyxl import Workbook
from PIL import Image
import pytest

from cep.models import LOCAL, SourceAudit
from cep.services.identifiants import insee_de_id_imm

NS = ('xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
      'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"')

# En-têtes d'un vrai fichier audit (extrait) : deux « Auditeur », deux « Audit ».
ENTETES = ["Date Analyse", "ID imm", "INSEE", "Adresse", "Analyse nombre de Logement", "ID erreur", "CDP", "Audit", "Date audit",
           "Auditeur", "Validation finale", "Audit", "auditeur"]


def png(couleur=(255, 255, 255), taille=(1168, 385), bruit=False, mode="RGB") -> bytes:
    image = Image.new(mode, taille, couleur)
    if bruit:
        rnd = random.Random(1)
        pixels = image.load()
        for x in range(0, taille[0], 3):
            for y in range(0, taille[1], 3):
                pixels[x, y] = (rnd.randrange(256), rnd.randrange(256), rnd.randrange(256))
    tampon = io.BytesIO()
    image.save(tampon, "PNG")
    return tampon.getvalue()


def jpeg_photo() -> bytes:
    image = Image.new("RGB", (256, 76))
    pixels = image.load()
    for x in range(256):
        for y in range(76):
            pixels[x, y] = (x % 256, (y * 3) % 256, (x + y) % 256)
    tampon = io.BytesIO()
    image.save(tampon, "JPEG", quality=85)
    return tampon.getvalue()


def ecrire_pptx(chemin: str, image: bytes | None = None, *, nom_media: str = "image38.png",
                externe: bool = False, logo_masque: bool = True) -> str:
    """PPT d'une diapositive ; ``image`` dans le cadre ``<p:pic>`` (``None`` : pas de cadre)."""
    os.makedirs(os.path.dirname(chemin), exist_ok=True)
    pic = ""
    rels = ('<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
            'relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>')
    if image is not None or externe:
        attribut = 'r:link="rId2"' if externe else 'r:embed="rId2"'
        pic = (f'<p:pic><p:nvPicPr><p:cNvPr id="3" name="Image 9"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>'
               f'<p:blipFill><a:blip {attribut}/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
               f'<p:spPr><a:xfrm><a:off x="1" y="1"/><a:ext cx="7043084" cy="2098599"/></a:xfrm></p:spPr></p:pic>')
        cible = "https://exemple.invalid/photo.jpg\" TargetMode=\"External" if externe else f"../media/{nom_media}"
        rels += (f'<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
                 f'relationships/image" Target="{cible}"/>')
    slide = (f'<?xml version="1.0" encoding="UTF-8"?><p:sld {NS}><p:cSld><p:spTree>'
             f'<p:sp><p:txBody><a:p><a:r><a:t>04001 : adresse au 1 RUE X</a:t></a:r></a:p></p:txBody></p:sp>'
             f'{pic}</p:spTree></p:cSld></p:sld>')
    with zipfile.ZipFile(chemin, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", "<Types/>")
        z.writestr("ppt/presentation.xml", f"<p:presentation {NS}/>")
        z.writestr("ppt/slides/slide1.xml", slide)
        z.writestr("ppt/slides/_rels/slide1.xml.rels",
                   f'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/'
                   f'2006/relationships">{rels}</Relationships>')
        if logo_masque:        # un logo dans le masque ne doit jamais compter
            z.writestr("ppt/slideMasters/slideMaster1.xml", f'<p:sldMaster {NS}><a:blip r:embed="rId9"/></p:sldMaster>')
            z.writestr("ppt/media/logo.png", png((10, 120, 200), (40, 40), bruit=True))
        if image is not None and not externe:
            z.writestr(f"ppt/media/{nom_media}", image)
    return chemin


def ecrire_audit(chemin: str, lignes: list[dict], entetes: list[str] = ENTETES, onglet: str = "Audit") -> str:
    """Fichier audit ; ``lignes`` : dicts par libellé (« auditeur (AX) » non géré : clé ``auditeur2``)."""
    os.makedirs(os.path.dirname(chemin), exist_ok=True)
    classeur = Workbook()
    feuille = classeur.active
    feuille.title = onglet
    classeur.create_sheet("Autre")
    feuille.append(entetes)
    for ligne in lignes:
        rangee = []
        vus: dict[str, int] = {}
        for nom in entetes:
            vus[nom] = vus.get(nom, 0) + 1
            cle = nom if vus[nom] == 1 else f"{nom}{vus[nom]}"
            rangee.append(ligne.get(cle))
        feuille.append(rangee)
    classeur.save(chemin)
    return chemin


def ligne(id_imm, id_erreur, cdp="IA BABAYAGA", auditeur="IA BABAYAGA", **autres) -> dict:
    return {"ID imm": id_imm, "ID erreur": id_erreur, "CDP": cdp, "Auditeur": auditeur,
            "INSEE": (id_erreur or insee_de_id_imm(id_imm))[:5], "Adresse": "1 RUE X", **autres}


@pytest.fixture
def images():
    return {"blanc": png(), "photo": jpeg_photo(), "bruit": png(bruit=True, taille=(120, 60))}


@pytest.fixture
def racine(tmp_path, images):
    """Arborescence complète :

    Dep04/04001 : 3 lignes ciblées (2 ID imm sur 04001_1 → photo ; 04001_2 → cadre blanc),
                  1 ligne non ciblée (CDP différent), 1 « IA Babayaga » (casse), 1 sans ID erreur,
                  1 ciblée dont le PPT manque (04001_9).
    Dep2A/2A004 : PPT directement dans le dossier de la commune (pas de sous-dossier analyse).
    Dep05/05001 : pas de fichier audit.
    DepLAPOSTE/Dep13/13001 : commune La Poste, PPT sans aucune image.
    """
    r = tmp_path / "racine"
    c = r / "Dep04" / "04001"
    ecrire_audit(str(c / "audit_04001.xlsx"), [
        ligne("ID-04001000001A", "04001_1", **{"Date audit": 46000}),
        ligne("ID-04001000002B", "04001_1"),
        ligne("ID-04001000003C", "04001_2", **{"Analyse nombre de Logement": "IPE et SNA NOK"}),
        ligne("ID-04001000004D", "04001_3", cdp="Jessica TOHOURI"),
        ligne("ID-04001000005E", "04001_4", auditeur="IA Babayaga"),
        ligne("ID-04001000006F", None),
        {**ligne("ID-04001000007G", "04001_9"), "auditeur": "AUTRE"},   # colonne L « auditeur »
    ])
    ecrire_pptx(str(c / "analyse" / "cas_analyse_04001_1.pptx"), images["photo"], nom_media="image_sat.jpeg")
    ecrire_pptx(str(c / "analyse" / "cas_analyse_04001_2.pptx"), images["blanc"])
    ecrire_pptx(str(c / "analyse" / "cas_analyse_04001_3.pptx"), images["blanc"])
    ecrire_pptx(str(c / "analyse" / "cas_analyse_04001_4.pptx"), images["blanc"])
    (c / "analyse" / "~$cas_analyse_04001_9.pptx").write_bytes(b"verrou")

    corse = r / "Dep2A" / "2A004"
    ecrire_audit(str(corse / "audit_2A004.xlsx"), [ligne("ID-2A004000001A", "2A004_1")])
    ecrire_pptx(str(corse / "cas_analyse_2A004_1.pptx"), images["bruit"])

    (r / "Dep05" / "05001").mkdir(parents=True)

    poste = r / "DepLAPOSTE" / "Dep13" / "13001"
    ecrire_audit(str(poste / "audit_13001.xlsx"), [ligne("ID-13001000001A", "13001_1")])
    ecrire_pptx(str(poste / "analyse" / "cas_analyse_13001_1.pptx"), None)
    return r


@pytest.fixture
def source(racine):
    return SourceAudit(LOCAL, str(racine))
