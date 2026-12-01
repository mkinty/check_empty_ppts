"""Un PPT a-t-il une image ? Cas réels de bp_app et cas limites."""

from __future__ import annotations

import os

import pytest

from cep.models import StatutPpt
from cep.services.analyse_ppt import analyser_ppt, image_vide

from .conftest import ecrire_pptx, png

TEMPLATE_BP_APP = os.path.join(os.path.dirname(__file__), "..", "..", "bp_app", "templates",
                               "pptx_template_vierge.pptx")


def test_photo_satellite_est_une_image(tmp_path, images):
    r = analyser_ppt(ecrire_pptx(str(tmp_path / "a.pptx"), images["photo"], nom_media="image_sat.jpeg"))
    assert r.statut is StatutPpt.AVEC_IMAGE
    assert r.nb_images == 1 and r.nb_images_vides == 0


def test_cadre_blanc_du_modele_est_vierge(tmp_path, images):
    r = analyser_ppt(ecrire_pptx(str(tmp_path / "a.pptx"), images["blanc"]))
    assert r.statut is StatutPpt.VIERGE
    assert "cadre photo vide" in r.detail
    assert r.nb_images_vides == 1


def test_sans_aucune_image_est_vierge_logo_du_masque_ignore(tmp_path):
    r = analyser_ppt(ecrire_pptx(str(tmp_path / "a.pptx"), None, logo_masque=True))
    assert r.statut is StatutPpt.VIERGE
    assert r.detail == "aucune image sur la diapositive"


def test_image_liee_compte_comme_image(tmp_path):
    assert analyser_ppt(ecrire_pptx(str(tmp_path / "a.pptx"), None, externe=True)).statut is StatutPpt.AVEC_IMAGE


@pytest.mark.parametrize("donnees, vide", [
    (png((255, 255, 255)), True),
    (png((0, 0, 0), (50, 50)), True),
    (png((10, 10, 10, 0), (50, 50), mode="RGBA"), True),         # transparente
    (png(bruit=True, taille=(80, 40)), False),
    (b"", True),
    (b"<svg>pas une image matricielle</svg>", False),            # non décodable : jamais « vide »
])
def test_image_vide(donnees, vide):
    assert image_vide(donnees) is vide


def test_fichier_corrompu_illisible(tmp_path):
    chemin = tmp_path / "a.pptx"
    chemin.write_bytes(b"pas un zip")
    r = analyser_ppt(str(chemin))
    assert r.statut is StatutPpt.ILLISIBLE


def test_format_ppt_ancien_illisible(tmp_path):
    chemin = tmp_path / "a.ppt"
    chemin.write_bytes(b"\xd0\xcf\x11\xe0")
    assert analyser_ppt(str(chemin)).statut is StatutPpt.ILLISIBLE


def test_archive_sans_diapositive(tmp_path):
    import zipfile
    chemin = tmp_path / "a.pptx"
    with zipfile.ZipFile(chemin, "w") as z:
        z.writestr("[Content_Types].xml", "<Types/>")
    assert analyser_ppt(str(chemin)).statut is StatutPpt.ILLISIBLE


@pytest.mark.skipif(not os.path.isfile(TEMPLATE_BP_APP), reason="modèle de bp_app absent")
def test_modele_vierge_de_bp_app_est_vierge():
    """Le vrai modèle (2 Mo, 9 masques pleins de logos) : son cadre blanc ne compte pas."""
    r = analyser_ppt(TEMPLATE_BP_APP)
    assert r.statut is StatutPpt.VIERGE
    assert r.nb_images == 1 and r.nb_images_vides == 1
