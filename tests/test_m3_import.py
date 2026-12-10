import hashlib
import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
from m2_identity import new_id
from m3_core import qmd_body_sha256, write_custom_properties
from m3_transaction import FileTransaction
from importlib.machinery import SourceFileLoader
from unittest.mock import patch

import importlib.util
spec = importlib.util.spec_from_loader("m3_importer", SourceFileLoader("m3_importer", str(ROOT / "scripts" / "import-pptx.py")))
importer = importlib.util.module_from_spec(spec)
spec.loader.exec_module(importer)

from PIL import Image
from pptx import Presentation
from pptx.util import Inches


DOC = "document-123e4567-e89b-42d3-a456-426614174000"
SID = "slide-123e4567-e89b-42d3-a456-426614174001"
EID = "element-123e4567-e89b-42d3-a456-426614174002"


def make_deck(root: Path, *, extra_textbox=False, caption=True, title_marker=False, crop=None):
    qmd = root / "deck.qmd"
    qmd.write_bytes(b"\xef\xbb\xbf---\r\ntitle: Deck\r\ncustom: keep\r\n---\r\n\n## Old {slide-id=\"" + SID.encode() + b"\"}\n\nOriginal text\n")
    props = Presentation()
    slide = props.slides.add_slide(props.slide_layouts[1])
    slide.name = SID
    title_shape = slide.shapes.title
    title_shape.text = "Edited title"
    body = slide.placeholders[1]
    tf = body.text_frame
    tf.clear()
    tf.paragraphs[0].text = "Ordinary paragraph"
    p = tf.add_paragraph()
    p.text = "Bullet item"
    pp = p._p.get_or_add_pPr()
    pp.append(pp.makeelement("{http://schemas.openxmlformats.org/drawingml/2006/main}buChar", {"char": "•"}))
    p2 = tf.add_paragraph()
    p2.text = "Numbered item"
    pp2 = p2._p.get_or_add_pPr()
    pp2.append(pp2.makeelement("{http://schemas.openxmlformats.org/drawingml/2006/main}buAutoNum", {"type": "arabicPeriod"}))
    img = root / "source.png"
    Image.new("RGB", (32, 24), "red").save(img)
    picture = slide.shapes.add_picture(str(img), Inches(1), Inches(3), Inches(2), Inches(1.5))
    picture.name = EID
    if crop:
        fill = picture._element.find("{http://schemas.openxmlformats.org/presentationml/2006/main}blipFill")
        attrs = {"left": "l", "top": "t", "right": "r", "bottom": "b"}
        src = fill.makeelement("{http://schemas.openxmlformats.org/drawingml/2006/main}srcRect", {attrs[k]: str(v) for k, v in crop.items()})
        fill.append(src)
    if caption:
        caption_box = slide.shapes.add_textbox(Inches(1), Inches(4.6), Inches(2), Inches(.3))
        caption_box.name = f"mdst-caption-{EID}"
        caption_box.text = "A caption"
    if extra_textbox:
        slide.shapes.add_textbox(Inches(1), Inches(5), Inches(2), Inches(.3)).text = "Unsupported"
    if title_marker:
        title_slide = props.slides.add_slide(props.slide_layouts[0])
        title_slide.name = f"mdst-title-{DOC.removeprefix('document-')}"
        title_slide.shapes.title.text = "Deck"
        # Match the T-301 Quarto render output: only the generated title
        # placeholder is local; the unused layout subtitle stays inherited.
        for shape in list(title_slide.shapes):
            if shape.is_placeholder and int(shape.placeholder_format.type) == 4:
                shape._element.getparent().remove(shape._element)
    pptx = root / "deck.pptx"
    props.save(pptx)
    write_custom_properties(pptx, {
        "md-slide-tool.managed": "1",
        "md-slide-tool.format-version": "1",
        "md-slide-tool.document-id": DOC,
        "md-slide-tool.qmd-body-sha256": qmd_body_sha256(qmd.read_bytes()),
    })
    assets = root / "deck.assets.json"
    assets.write_text(json.dumps({"schemaVersion": 2, "documentId": DOC,
        "slideSize": {"width": int(props.slide_width), "height": int(props.slide_height), "unit": "emu"},
        "elements": [{"slideId": SID, "elementId": EID, "type": "image", "path": "source.png",
                      "x": int(picture.left), "y": int(picture.top), "width": int(picture.width), "height": int(picture.height)}]}), encoding="utf-8")
    return pptx, qmd, assets


def do_import(pptx, qmd, assets):
    props = importer.read_custom_properties(pptx)
    tx = FileTransaction(qmd.parent, props["md-slide-tool.document-id"])
    result = importer.reconstruct(pptx, qmd, assets, tx)
    tx.commit()
    return result


class M3ImportTests(unittest.TestCase):
    def test_postprocess_ignores_legacy_image_layouts_and_keeps_slide_ids(self):
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            qmd = root / "rendered.qmd"
            qmd.write_text(
                f'## Normal {{slide-id="{SID}"}}\n\nBody text\n\n![Caption](source.png)\n',
                encoding="utf-8",
            )
            pptx = root / "rendered.pptx"
            prs = Presentation()
            slide = prs.slides.add_slide(prs.slide_layouts[1])
            slide.shapes.title.text = "Normal"
            prs.save(pptx)
            assets = root / "rendered.assets.json"
            assets.write_text(json.dumps({
                "schemaVersion": 2,
                "documentId": DOC,
                "slideSize": {"width": int(prs.slide_width), "height": int(prs.slide_height), "unit": "emu"},
                "elements": [{"slideId": SID, "elementId": EID, "type": "image", "path": "source.png",
                              "x": 0, "y": 0, "width": 100, "height": 100}],
            }), encoding="utf-8")
            command = [sys.executable, str(ROOT / "scripts" / "postprocess-pptx.py"),
                       "--pptx", str(pptx), "--assets", str(assets), "--qmd", str(qmd)]
            result = subprocess.run(command, text=True, capture_output=True)
            self.assertEqual(result.returncode, 0, result.stderr)
            self.assertIn("M7-WARNING:", result.stdout)
            self.assertIn("source.png", result.stdout)
            data = json.loads(assets.read_text(encoding="utf-8"))
            self.assertEqual(data["elements"], [])
            reopened = Presentation(str(pptx))
            self.assertEqual(reopened.slides[0].name, SID)
            self.assertFalse(any(shape.shape_type == 13 for shape in reopened.slides[0].shapes))

    def test_import_escapes_literal_pptx_text_from_markdown_structure(self):
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            pptx, qmd, assets = make_deck(root, caption=False)
            prs = Presentation(str(pptx))
            slide = next(s for s in prs.slides if s.name == SID)
            slide.shapes.title.text = "# Heading <img>"
            body = next(s for s in slide.shapes if s.is_placeholder and int(s.placeholder_format.type) in (2, 7))
            body.text_frame.paragraphs[0].text = "![literal](evil.png)"
            body.text_frame.paragraphs[1].text = "- nested"
            body.text_frame.paragraphs[2].text = "1. numbered"
            prs.save(pptx)
            write_custom_properties(pptx, {
                "md-slide-tool.qmd-body-sha256": qmd_body_sha256(qmd.read_bytes())
            })

            do_import(pptx, qmd, assets)
            body = qmd.read_bytes().decode("utf-8")
            self.assertIn(r"## \# Heading \<img\> {slide-id=", body)
            self.assertIn(r"\!\[literal\]\(evil\.png\)", body)
            self.assertIn(r"- \- nested", body)
            self.assertIn(r"1. 1\. numbered", body)
            self.assertNotIn("![literal](evil.png)", body)
            self.assertNotIn("<img>", body)

    def test_t301_fixture_confirms_inherited_bullet_classification(self):
        prs = Presentation(str(ROOT / "tests" / "fixtures" / "m3" / "structure.pptx"))
        content = next(shape for slide in prs.slides for shape in slide.shapes
                       if shape.is_placeholder and int(shape.placeholder_format.type) == 7)
        self.assertEqual([kind for kind, _ in importer.text_and_kind(content)],
                         ["paragraph", "bullet", "bullet", "numbered", "numbered"])

    def test_supported_title_layouts_with_lost_markers_are_ambiguous_even_with_slide_ids(self):
        # The checked-in T-301 templates provide CENTER_TITLE + SUBTITLE.
        for fixture i