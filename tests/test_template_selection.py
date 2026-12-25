from __future__ import annotations

import json
import importlib.util
import hashlib
import re
import shutil
import subprocess
import sys
import tempfile
import unittest
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path
from unittest.mock import patch

from pptx import Presentation
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls, qn
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.util import Cm

ROOT = Path(__file__).parents[1]
SCRIPTS = ROOT / "scripts"
if str(SCRIPTS) not in sys.path:
    sys.path.insert(0, str(SCRIPTS))
SERVER_PATH = ROOT / "mcp" / "server.py"
SPEC = importlib.util.spec_from_file_location("slide_mcp_server_template_selection", SERVER_PATH)
server = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(server)

def add_second_master_reference(pptx_path: Path) -> None:
    """Clone a master and its layouts into distinct package parts for a synthetic fixture."""
    rel_ns = "http://schemas.openxmlformats.org/package/2006/relationships"
    p_ns = "http://schemas.openxmlformats.org/presentationml/2006/main"
    r_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ct_ns = "http://schemas.openxmlformats.org/package/2006/content-types"
    ET.register_namespace("", rel_ns)
    ET.register_namespace("p", p_ns)
    ET.register_namespace("r", r_ns)
    ET.register_namespace("ct", ct_ns)
    with zipfile.ZipFile(pptx_path, "r") as source:
        files = {item.filename: source.read(item.filename) for item in source.infolist()}

    master_path = "ppt/slideMasters/slideMaster1.xml"
    master_rels_path = "ppt/slideMasters/_rels/slideMaster1.xml.rels"
    master_rels = ET.fromstring(files[master_rels_path])
    layout_relations = [rel for rel in master_rels if rel.get("Type", "").endswith("/slideLayout")]
    layout_mapping = {}
    for index, relation in enumerate(layout_relations, start=1):
        old_target = relation.get("Target")
        old_path = "ppt/slideLayouts/" + Path(old_target).name
        new_name = f"slideLayoutSecond{index}.xml"
        new_path = "ppt/slideLayouts/" + new_name
        layout_mapping[old_path] = new_path
        relation.set("Target", "../slideLayouts/" + new_name)
        layout_xml = ET.fromstring(files[old_path])
        c_sld = layout_xml.find(f"{{{p_ns}}}cSld")
        if c_sld is not None:
            c_sld.set("name", f"Synthetic Second Master Layout {index}")
        files[new_path] = ET.tostring(layout_xml, encoding="utf-8", xml_declaration=True)
        old_rels_path = "ppt/slideLayouts/_rels/" + Path(old_path).name + ".rels"
        if old_rels_path in files:
            cloned_rels = ET.fromstring(files[old_rels_path])
            for rel in cloned_rels:
                if rel.get("Type", "").endswith("/slideMaster"):
                    rel.set("Target", "../slideMasters/slideMasterSecond.xml")
            files["ppt/slideLayouts/_rels/" + new_name + ".rels"] = ET.tostring(
                cloned_rels, encoding="utf-8", xml_declaration=True)

    master_xml = ET.fromstring(files[master_path])
    c_sld = master_xml.find(f"{{{p_ns}}}cSld")
    if c_sld is not None:
        c_sld.set("name", "Synthetic Independent Second Master")
    # Give the cloned master an independent theme relation and body style.
    theme_path = "ppt/theme/theme1.xml"
    theme_xml = ET.fromstring(files[theme_path])
    a_ns = "http://schemas.openxmlformats.org/drawingml/2006/main"
    clr = theme_xml.find(f".//{{{a_ns}}}clrScheme/{{{a_ns}}}accent1")
    color = next(iter(clr))
    color.set("val", "D12A7A")
    minor = theme_xml.find(f".//{{{a_ns}}}fontScheme/{{{a_ns}}}minorFont/{{{a_ns}}}latin")
    minor.set("typeface", "Synthetic Second Theme")
    files["ppt/theme/themeSecond.xml"] = ET.tostring(theme_xml, encoding="utf-8", xml_declaration=True)
    tx_styles = master_xml.find(f"{{{p_ns}}}txStyles/{{{p_ns}}}bodyStyle")
    lvl = tx_styles.find(f"{{{a_ns}}}lvl1pPr") if tx_styles is not None else None
    if lvl is not None:
        run = lvl.find(f"{{{a_ns}}}defRPr")
        if run is not None:
            run.set("sz", "1800")
        bullet = lvl.find(f"{{{a_ns}}}buChar")
        if bullet is not None:
            bullet.set("char", "◆")
    for shape in master_xml.iter(f"{{{p_ns}}}sp"):
        solid = shape.find(f".//{{{a_ns}}}solidFill")
        rgb = solid.find(f"{{{a_ns}}}srgbClr") if solid is not None else None
        if rgb is not None and rgb.get("val", "").upper() == "0066FF":
            solid.remove(rgb)
            ET.SubElement(solid, f"{{{a_ns}}}schemeClr", {"val": "accent1"})
    files["ppt/slideMasters/slideMasterSecond.xml"] = ET.tostring(
        master_xml, encoding="utf-8", xml_declaration=True)
    theme_relationship = next((rel for rel in master_rels
                               if rel.get("Type") == RT.THEME), None)
    if theme_relationship is None:
        theme_relationship = ET.SubElement(master_rels, f"{{{rel_ns}}}Relationship", {
            "Id": "rIdSyntheticTheme", "Type": RT.THEME,
        })
    theme_relationship.set("Target", "../theme/themeSecond.xml")
    files["ppt/slideMasters/_rels/slideMasterSecond.xml.rels"] = ET.tostring(
        master_rels, encoding="utf-8", xml_declaration=True)

    presentation_rels_path = "ppt/_rels/presentation.xml.rels"
    presentation_rels = ET.fromstring(files[presentation_rels_path])
    used_ids = {rel.get("Id") for rel in presentation_rels}
    relationship_id = next(f"rId{number}" for number in range(1, 1000)
                           if f"rId{number}" not in used_ids)
    ET.SubElement(presentation_rels, f"{{{rel_ns}}}Relationship", {
        "Id": relationship_id,
        "Type": RT.SLIDE_MASTER,
        "Target": "slideMasters/slideMasterSecond.xml",
    })
    files[presentation_rels_path] = ET.tostring(
        presentation_rels, encoding="utf-8", xml_declaration=True)

    presentation_xml_path = "ppt/presentation.xml"
    presentation_xml = ET.fromstring(files[presentation_xml_path])
    master_list = presentation_xml.find(f"{{{p_ns}}}sldMasterIdLst")
    master_list.append(ET.Element(f"{{{p_ns}}}sldMasterId", {
        "id": "2147483648", f"{{{r_ns}}}id": relationship_id,
    }))
    files[presentation_xml_path] = ET.tostring(
        presentation_xml, encoding="utf-8", xml_declaration=True)

    content_types_path = "[Content_Types].xml"
    content_types = ET.fromstring(files[content_types_path])
    for path, content_type in [
        ("/ppt/slideMasters/slideMasterSecond.xml",
         "application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"),
        ("/ppt/theme/themeSecond.xml",
         "application/vnd.openxmlformats-officedocument.theme+xml"),
        *(("/" + path, "application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml")
          for path in layout_mapping.values()),
    ]:
        ET.SubElement(content_types, f"{{{ct_ns}}}Override", {
            "PartName": path, "ContentType": content_type,
        })
    files[content_types_path] = ET.tostring(content_types, encoding="utf-8", xml_declaration=True)

    with zipfile.ZipFile(pptx_path, "w", zipfile.ZIP_DEFLATED) as target:
        for name, data in files.items():
            target.writestr(name, data)


def summary_response(deck_id: str) -> list:
    return [server.TextContent(type="text", text=json.dumps({
        "deck_id": deck_id,
        "status": "success",
        "design_check": {"state": "passed"},
        "warnings": [],
    }))]


class TemplateSelectionTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.root = Path(self.temp.name)

    def tearDown(self):
        self.temp.cleanup()

    def _composite_template(self) -> Path:
        source = ROOT / "mcp" / "templates" / "company_blue" / "template.pptx"
        target = self.root / "composite.pptx"
        shutil.copy2(source, target)
        add_second_master_reference(target)
        return target

    def test_mcp_tool_count_remains_twelve(self):
        source = SERVER_PATH.read_text(encoding="utf-8")
        self.assertEqual(len(re.findall(r"(?m)^@mcp\.tool\(\)", source)), 12)

    def test_second_master_layout_and_cover_layout_are_applied(self):
        template = self._composite_template()
        prs = Presentation(str(template))
        self.assertEqual(len(prs.slide_masters), 2)
        master = prs.slide_masters[1]
        self.assertNotEqual(prs.slide_masters[0].part.partname, master.part.partname)
        self.assertEqual(master.name, "Synthetic Independent Second Master")
        title_layouts = [i for i, layout in enumerate(master.slide_layouts)
                         if any(getattr(shape, "is_placeholder", False)
                                and int(shape.placeholder_format.type) in (1, 3)
                                for shape in layout.shapes)]
        normal_index = title_layouts[0]
        cover_index = title_layouts[-1]
        normal = master.slide_layouts[normal_index]
        cover = master.slide_layouts[cover_index]
        prs.slides.add_slide(prs.slide_layouts[0])
        prs.slides.add_slide(prs.slide_layouts[0])

        from scripts.freeform_pptx import apply_template_selection

        apply_template_selection(prs, {
            "master_index": 1,
            "layout_index": normal_index,
            "cover_layout_index": cover_index,
            "master_name": master.name,
            "layout_name": normal.name,
        })
        self.assertIs(prs.slides[0].slide_layout.part, cover.part)
        self.assertIs(prs.slides[1].slide_layout.part, normal.part)
        self.assertIs(prs.slides[0].slide_layout.slide_master.part, master.part)
        self.assertIs(prs.slides[1].slide_layout.slide_master.part, master.part)

    def test_freeform_generation_uses_selected_master_and_cover_layout(self):
        template = self._composite_template()
        source = Presentation(str(template))
        master = source.slide_masters[1]
        title_indices = [i for i, layout in enumerate(master.slide_layouts)
                         if any(getattr(shape, "is_placeholder", False)
                                and int(shape.placeholder_format.type) in (1, 3)
                                for shape in layout.shapes)]
        normal_index, cover_index = title_indices[-1], title_indices[0]
        deck = self.root / "deck"
        deck.mkdir()
        shutil.copy2(template, deck / "template.pptx")
        (deck / "deck.json").write_text(json.dumps({
            "template_id": "company_blue",
            "template_selection": {"master_index": 1, "layout_index": normal_index,
                                   "cover_layout_index": cover_index},
        }), encoding="utf-8")
        qmd = deck / "deck.qmd"
        qmd.write_text(
            "---\nmd-slide-tool-format: freeform-v1\ntemplate-id: synthetic\n"
            "reference-doc: template.pptx\nformat:\n  pptx:\n    slide-level: 2\n---\n\n"
            "## Cover\n\n```slide-elements\n- id: cover-shape\n  type: shape\n  shape: rectangle\n  x: 1\n  y: 1\n  w: 2\n  h: 1\n```\n\n"
            "## Body\n\n- selected body bullet\n\n```slide-elements\n- id: body-shape\n  type: shape\n  shape: rectangle\n  fill: accent1\n  x: 1\n  y: 1\n  w: 2\n  h: 1\n```\n",
            encoding="utf-8",
        )
        from scripts.freeform_pptx import generate

        generate(deck / "deck.pptx", qmd)
        result = Presentation(str(deck / "deck.pptx"))
        expected_master = result.slide_masters[1]
        from scripts.freeform_pptx import _master_body_text_style, _theme_palette, _font_scheme
        selected_palette = _theme_palette(template, expected_master)
        self.assertEqual(selected_palette["accent1"], "#D12A7A")
        self.assertEqual(_font_scheme(template, expected_master)["minor"], "Synthetic Second Theme")
        self.assertEqual(_master_body_text_style(template, expected_master)["font_size_pt"], 18)
        self.assertEqual(_master_body_text_style(template, expected_master)["bullet_char"], "◆")
        self.assertIs(result.slides[0].slide_layout.part, expected_master.slide_layouts[cover_index].part)
        self.assertIs(result.slides[1].slide_layout.part, expected_master.slide_layouts[normal_index].part)
        self.assertIs(result.slides[0].slide_layout.slide_master.part, expected_master.part)
        self.assertIs(result.slides[1].slide_layout.slide_master.part, expected_master.part)
        body = next(shape for shape in result.slides[1].shapes if shape.name == "mdst-freeform-body")
        self.assertIsNone(body.text_frame.paragraphs[0].runs[0].font.name)
        self.assertEqual(body.text_frame.paragraphs[0].runs[0].font.size.pt, 18)
        self.assertIn("char=\"◆\"", body.text_frame.paragraphs[0]._p.xml)
        accent_shape = next(shape for shape in result.slides[1].shapes if shape.name == "mdst-freeform-body-shape")
        self.assertEqual(str(accent_shape.fill.fore_color.rgb), "D12A7A")
        template_root = self.root / "synthetic-templates"
        template_folder = template_root / "company_blue"
        shutil.copytree(ROOT / "mcp" / "templates" / "company_blue", template_folder)
        shutil.copy2(template, template_folder / "template.pptx")
        with patch.object(server, "TEMPLATE_ROOT", template_root):
            info = server._template_info("company_blue")
        facts = info["facts"]["masters"]
        second_facts = facts[1]
        self.assertEqual(second_facts["theme"]["palette"]["accent1"], "#D12A7A")
        self.assertEqual(second_facts["fonts"]["minor"], "Synthetic Second Theme")
        self.assertEqual(second_facts["body_text_style"]["font_size_pt"], 18)
        self.assertEqual(info["fonts"]["major_latin"], info["facts"]["masters"][0]["fonts"]["major"])
        self.assertEqual(info["fonts"]["minor_latin"], info["facts"]["masters"][0]["fonts"]["minor"])
        self.assertEqual(info["theme_palette"], info["facts"]["masters"][0]["theme"]["palette"])
        self.assertIn("text_box_defaults", info)
        self.assertEqual(info["text_box_defaults"]["font_size_pt"],
                         info["facts"]["masters"][0]["body_text_style"]["font_size_pt"])
        self.assertEqual(info["text_box_defaults"]["bullet_char"],
                         info["facts"]["masters"][0]["body_text_style"]["bullet_char"])

    def test_builtin_template_freeform_generation_remains_clean(self):
        from scripts.freeform_pptx import generate

        body = (
            "## One\n\n```slide-elements\n- id: item-1\n  type: shape\n"
            "  shape: rectangle\n  x: 1\n  y: 1\n  w: 4\n  h: 2\n```\n"
        )
        for template_id in ("company_blue", "waves_blue", "garden_green"):
            with self.subTest(template_id=template_id):
                deck = self.root / template_id
                deck.mkdir()
                shutil.copy2(ROOT / "mcp" / "templates" / template_id / "template.pptx",
                             deck / "template.pptx")
                (deck / "deck.json").write_text(json.dumps({"template_id": template_id}), encoding="utf-8")
                qmd = deck / "deck.qmd"
                qmd.write_text(
                    "---\nmd-slide-tool-format: freeform-v1\n"
                    f"template-id: {template_id}\nreference-doc: template.pptx\n"
                    "format:\n  pptx:\n    slide-level: 2\n---\n\n" + body,
                    encoding="utf-8",
                )
                warnings = generate(deck / "deck.pptx", qmd)
                self.assertEqual(warnings, [])
                self.assertEqual(server._design_check(qmd, "freeform", 1)["state"], "passed")

    def test_builtin_templates_m7_postprocess_apply_selected_layout(self):
        from scripts.freeform_pptx import _remove_existing_slides
        from scripts.m7_generate import generate

        for template_id in ("company_blue", "waves_blue", "garden_green"):
            with self.subTest(template_id=template_id):
                case = self.root / f"m7-{template_id}"
                case.mkdir()
                template = ROOT / "mcp" / "templates" / template_id / "template.pptx"
                shutil.copy2(template, case / "template.pptx")
                add_second_master_reference(case / "template.pptx")
                presentation = Presentation(str(case / "template.pptx"))
                source_master = presentation.slide_masters[0]
                master = presentation.slide_masters[1]
                cover_index = next(
                    i for i, layout in enumerate(master.slide_layouts)
                    if {int(shape.placeholder_format.type) for shape in layout.placeholders}
                    .issuperset({3, 4})
                )
                body_index = next(
                    i for i, layout in enumerate(master.slide_layouts)
                    if i != cover_index and {int(shape.placeholder_format.type)
                                             for shape in layout.placeholders}.intersection({2, 7})
                )
                _remove_existing_slides(presentation)
                cover = presentation.slides.add_slide(source_master.slide_layouts[cover_index])
                body = presentation.slides.add_slide(source_master.slide_layouts[body_index])
                for shape in cover.placeholders:
                    if int(shape.placeholder_format.type) in (1, 3):
                        shape.text = "Synthetic Cover"
                    elif int(shape.placeholder_format.type) == 4:
                        shape.text = "Synthetic Subtitle"
                for shape in body.placeholders:
                    if int(shape.placeholder_format.type) in (1, 3):
                        shape.text = "Body"
                pptx = case / "deck.pptx"
                presentation.save(str(pptx))
                (case / "deck.json").write_text(json.dumps({
                    "template_selection": {"master_index": 1, "layout_index": body_index,
                                           "cover_layout_index": cover_index},
                }), encoding="utf-8")
                qmd = case / "deck.qmd"
                qmd.write_text(
                    "---\ntitle: Synthetic Cover\n---\n\n"
                    "## Body\n\nBody\n",
                    encoding="utf-8",
                )
                style = ROOT / "mcp" / "templates" / template_id / "style.css"
                warnings = generate(pptx, qmd, style)
                rendered = Presentation(str(pptx))
                self.assertEqual(warnings, [])
                self.assertEqual(len(rendered.slides), 2)
                self.assertIs(rendered.slides[0].slide_layout.part,
                              rendered.slide_masters[1].slide_layouts[cover_index].part)
                self.assertIs(rendered.slides[1].slide_layout.part,
                              rendered.slide_masters[1].slide_layouts[body_index].part)
                self.assertEqual(server._design_check(qmd, "legacy", 2)["state"], "accepted_simple")

    def test_legacy_and_separated_postprocess_apply_selected_layout(self):
        template = self._composite_template()
        source = Presentation(str(template))
        master = source.slide_masters[1]
        deck = self.root / "legacy-separated"
        deck.mkdir()
        cover_index = next(i for i, layout in enumerate(master.slide_layouts)
                           if {int(shape.placeholder_format.type) for shape in layout.placeholders}
                           .issuperset({3, 4}))
        normal_index = next(i for i, layout in enumerate(master.slide_layouts)
                            if i != cover_index and {int(shape.placeholder_format.type)
                                                    for shape in layout.placeholders}.intersection({2, 7}))
        from scripts.m7_generate import generate

        for has_cover_metadata in (True, False):
            for mode in ("legacy", "separated"):
                with self.subTest(mode=mode, has_cover_metadata=has_cover_metadata):
                    case = deck / f"{mode}-{has_cover_metadata}"
                    case.mkdir()
                    shutil.copy2(template, case / "template.pptx")
                    pptx = case / "deck.pptx"
                    presentation = Presentation(str(case / "template.pptx"))
                    from scripts.freeform_pptx import _remove_existing_slides
                    _remove_existing_slides(presentation)
                    selected_source_master = presentation.slide_masters[1]
                    for slide_index, label in enumerate(("Cover", "Body", "Third")):
                        selected_layout_index = cover_index if slide_index == 0 else normal_index
                        slide = presentation.slides.add_slide(selected_source_master.slide_layouts[selected_layout_index])
                        for shape in slide.shapes:
                            if not getattr(shape, "is_placeholder", False):
                                continue
                            placeholder_type = int(shape.placeholder_format.type)
                            if placeholder_type in (1, 3):
                                shape.text = "" if slide_index == 0 and has_cover_metadata else label
                            elif placeholder_type in (2, 7):
                                shape.text = ("Body", "More body", "Third body")[slide_index]
                    presentation.save(str(pptx))
                    (case / "deck.json").write_text(json.dumps({
                        "template_selection": {"master_index": 1, "layout_index": normal_index,
                                               "cover_layout_index": cover_index},
                    }), encoding="utf-8")
                    cover_front = "title: Deck\nsubtitle: Sub\n" if has_cover_metadata else ""
                    qmd = case / "deck.qmd"
                    qmd.write_text(
                        "---\n" + cover_front + "---\n\n"
                        "## Cover\n\nBody\n\n"
                        "## Body\n\nMore body\n\n"
                        '::: {.slot name="selected-accent" x="2" y="4" w="29" h="6"}\n'
                        "Selected master accent\n:::\n\n"
                        "## Third\n\nThird body\n",
                        encoding="utf-8",
                    )
                    warnings = generate(pptx, qmd, ROOT / "mcp" / "templates" / "company_blue" / "style.css")
                    rendered = Presentation(str(pptx))
                    selected_master = rendered.slide_masters[1]
                    self.assertEqual(len(rendered.slides), 3)
                    accent_slots = [
                        shape for slide in rendered.slides for shape in slide.shapes
                        if shape.shape_type == 1
                        and shape.left == int(Cm(2))
                        and shape.top == int(Cm(4))
                        and shape.width == int(Cm(29))
                        and shape.height == int(Cm(6))
                    ]
                    self.assertEqual(len(accent_slots), 1)
                    self.assertEqual(str(accent_slots[0].line.color.rgb), "D12A7A")
                    self.assertEqual([slide.shapes.title.text for slide in rendered.slides],
                                     ["Deck" if has_cover_metadata else "Cover", "Body", "Third"])
                    if has_cover_metadata:
                        subtitle = next(shape for shape in rendered.slides[0].placeholders
                                        if int(shape.placeholder_format.type) == 4)
                        self.assertEqual(subtitle.text, "Sub")
                    body_text = [text for slide in rendered.slides for shape in slide.shapes
                                 if getattr(shape, "has_text_frame", False)
                                 for text in [shape.text] if text in {"Body", "More body", "Third body"}]
                    self.assertEqual(body_text, ["Body", "More body", "Third body"])
                    self.assertIs(rendered.slides[0].slide_layout.part,
                                  selected_master.slide_layouts[cover_index].part)
                    for slide_index, slide in enumerate(rendered.slides):
                        expected_layout = selected_master.slide_layouts[cover_index if slide_index == 0 else normal_index]
                        for placeholder in slide.placeholders:
                            expected = next((shape for shape in expected_layout.placeholders
                                             if int(shape.placeholder_format.idx) == int(placeholder.placeholder_format.idx)), None)
                            if expected is not None:
                                self.assertEqual((placeholder.left, placeholder.top, placeholder.width, placeholder.height),
                                                 (expected.left, expected.top, expected.width, expected.height))
                    self.assertEqual(server._design_check(qmd, mode, len(rendered.slides))["state"],
                                     "accepted_simple" if mode == "legacy" else "passed")
                    if has_cover_metadata:
                        self.assertEqual(warnings, [])
                    else:
                        self.assertEqual(len(warnings), 1)
                        self.assertIn("表紙", warnings[0])

    def test_legacy_and_separated_quarto_to_m7_end_to_end(self):
        quarto = shutil.which("quarto")
        real_quarto = quarto is not None

        root = self.root / "quarto-m7"
        root.mkdir()
        qmd_text = (
            "---\ntitle: Synthetic Cover\nsubtitle: Synthetic Subtitle\n"
            "format:\n  pptx:\n    reference-doc: template.pptx\n---\n\n"
            "## Body One\n\nBody marker one.\n\n"
            '::: {.slot name="body-slot-one" x="2" y="4" w="8" h="3"}\n'
            "BODY_SLOT_ONE\n:::\n\n"
            "## Body Two\n\nBody marker two.\n\n"
            '::: {.slot name="body-slot-two" x="12" y="4" w="8" h="3"}\n'
            "BODY_SLOT_TWO\n:::\n"
        )
        from scripts.m7_generate import generate

        for mode, has_explicit_cover in (("legacy", True), ("separated", False)):
            with self.subTest(mode=mode, has_explicit_cover=has_explicit_cover):
                case = root / mode
                case.mkdir()
                shutil.copy2(ROOT / "mcp" / "templates" / "company_blue" / "template.pptx",
                             case / "template.pptx")
                case_qmd = case / "deck.qmd"
                qmd_text_for_mode = qmd_text
                if mode == "separated":
                    qmd_text_for_mode = qmd_text_for_mode.replace(
                        "---\ntitle:", "---\nmd-slide-tool-format: separated-v1\ntitle:", 1
                    ).replace("## Body One\n", '## Body One {slide-id="body-one"}\n', 1)
                    qmd_text_for_mode = qmd_text_for_mode.replace(
                        "## Body Two\n", '## Body Two {slide-id="body-two"}\n', 1)
                if not has_explicit_cover:
                    qmd_text_for_mode += "\n::: {.grid}\n- Pattern | Body\n- Second | Card\n:::\n"
                case_qmd.write_text(qmd_text_for_mode, encoding="utf-8")
                self.assertEqual(server._qmd_generation_mode(case_qmd), mode)
                quarto_pptx = case / "quarto.pptx"
                if real_quarto:
                    completed = subprocess.run(
                        [quarto, "render", str(case_qmd), "--to", "pptx", "--output", "quarto.pptx"],
                        cwd=case, capture_output=True, text=True, check=False,
                    )
                    self.assertEqual(completed.returncode, 0, completed.stdout + completed.stderr)
                else:
                    # Reduced postprocess check: synthesize the Quarto-shaped
                    # source deck while keeping the same M7 inputs and output
                    # assertions below. The actual Quarto CLI remains unverified.
                    source = Presentation(str(case / "template.pptx"))
                    from scripts.freeform_pptx import _remove_existing_slides
                    _remove_existing_slides(source)
                    source_master = source.slide_masters[0]
                    source_layouts = list(source_master.slide_layouts)
                    source_cover_index = next(
                        i for i, layout in enumerate(source_layouts)
                        if {int(shape.placeholder_format.type) for shape in layout.placeholders}
                        .issuperset({3, 4})
                    )
                    source_body_index = next(
                        i for i, layout in enumerate(source_layouts)
                        if i != source_cover_index and
                        {int(shape.placeholder_format.type) for shape in layout.placeholders}
                        .intersection({2, 7})
                    )
                    for slide_index, layout_index in enumerate(
                            (source_cover_index, source_body_index, source_body_index)):
                        slide = source.slides.add_slide(source_layouts[layout_index])
                        for placeholder in slide.placeholders:
                            placeholder_type = int(placeholder.placeholder_format.type)
                            if slide_index == 0:
                                if placeholder_type in (1, 3):
                                    placeholder.text = "Synthetic Cover"
                                elif placeholder_type == 4:
                                    placeholder.text = "Synthetic Subtitle"
                            elif placeholder_type in (1, 3):
                                placeholder.text = f"Body {'One' if slide_index == 1 else 'Two'}"
                            elif placeholder_type in (2, 7):
                                placeholder.text = f"Body marker {'one' if slide_index == 1 else 'two'}."
                    source.save(str(quarto_pptx))
                self.assertTrue(quarto_pptx.is_file())

                # Add a separate synthetic destination master after Quarto
                # emits its source deck, so Quarto retains a valid package.
                template = case / "selected-template.pptx"
                shutil.copy2(quarto_pptx, template)
                add_second_master_reference(template)
                source = Presentation(str(template))
                selected_master = source.slide_masters[1]
                cover_index = next(i for i, layout in enumerate(selected_master.slide_layouts)
                                   if {int(shape.placeholder_format.type) for shape in layout.placeholders}
                                   .issuperset({3, 4}))
                body_index = next(i for i, layout in enumerate(selected_master.slide_layouts)
                                  if i != cover_index and {int(shape.placeholder_format.type)
                                                          for shape in layout.placeholders}.intersection({2, 7}))

                # Destination indices and positions differ from Quarto's source layouts.
                for layout_index, indexes, y in (
                        (cover_index, {3: 31, 4: 32}, 2.0),
                        (body_index, {1: 41, 3: 41, 2: 42, 7: 42}, 3.0)):
                    layout = selected_master.slide_layouts[layout_index]
                    for shape in layout.placeholders:
                        placeholder_type = int(shape.placeholder_format.type)
                        if placeholder_type in indexes:
                            ph = shape._element.xpath("./p:nvSpPr/p:nvPr/p:ph")[0]
                            ph.set("idx", str(indexes[placeholder_type]))
                            shape.top = int(Cm(y))
                            shape.left = int(Cm(4))
                            shape.width = int(Cm(24))
                            shape.height = int(Cm(2.5))
                source.save(str(template))
                selection = {"master_index": 1, "layout_index": body_index}
                if has_explicit_cover:
                    selection["cover_layout_index"] = cover_index
                pptx = case / "deck.pptx"
                shutil.copy2(template, pptx)
                (case / "deck.json").write_text(
                    json.dumps({"template_selection": selection}), encoding="utf-8")
                style = ROOT / "mcp" / "templates" / "company_blue" / "style.css"
                if not has_explicit_cover:
                    from m6_generate import parse_qmd
                    from m6_style import parse_style, part_is_usable
                    parsed = parse_qmd(qmd_text_for_mode)
                    self.assertTrue(any(pattern.part == "grid"
                                        for source_slide in parsed
                                        for pattern in source_slide.patterns))
                    self.assertTrue(part_is_usable(parse_style(style.read_text(encoding="utf-8")), "grid"))
                    before = pptx.read_bytes()
                    with patch("m6_generate.generate") as m6_generate_mock:
                        with self.assertRaisesRegex(RuntimeError, "表紙.*特定できず"):
                            generate(pptx, case_qmd, style)
                    m6_generate_mock.assert_not_called()
                    self.assertEqual(pptx.read_bytes(), before)
                    self.assertEqual(server._design_check(case_qmd, mode, 3)["state"], "not_checked")
                    continue
                warnings = generate(pptx, case_qmd, style)
                rendered = Presentation(str(pptx))
                self.assertEqual(len(rendered.slides), 3)
                slide_text = [
                    "\n".join(shape.text for shape in slide.shapes if getattr(shape, "has_text_frame", False))
                    for slide in rendered.slides
                ]
                self.assertIn("Synthetic Cover", slide_text[0])
                self.assertIn("Synthetic Subtitle", slide_text[0])
                self.assertIn("Body One", slide_text[1])
                self.assertIn("Body Two", slide_text[2])
                self.assertIn("BODY_SLOT_ONE", slide_text[1])
                self.assertNotIn("BODY_SLOT_ONE", slide_text[0])
                self.assertIn("BODY_SLOT_TWO", slide_text[2])
                self.assertNotIn("BODY_SLOT_TWO", slide_text[1])
                self.assertIs(rendered.slides[0].slide_layout.slide_master.part,
                              rendered.slide_masters[1].part)
                for slide_index, layout_index in ((0, cover_index), (1, body_index), (2, body_index)):
                    expected_layout = rendered.slide_masters[1].slide_layouts[layout_index]
                    slide = rendered.slides[slide_index]
                    self.assertIs(slide.slide_layout.part, expected_layout.part)
                    required_types = {1, 3, 4} if slide_index == 0 else {1, 2, 3, 7}
                    for target in expected_layout.placeholders:
                        if int(target.placeholder_format.type) not in required_types:
                            continue
                        matching = next((shape for shape in slide.placeholders
                                         if int(shape.placeholder_format.idx)
                                         == int(target.placeholder_format.idx)), None)
                        self.assertIsNotNone(matching, (slide_index, int(target.placeholder_format.idx)))
                        self.assertEqual((matching.left, matching.top, matching.width, matching.height),
                                         (target.left, target.top, target.width, target.height))
                self.assertEqual(len(warnings), 2)
                self.assertTrue(all("空白域" in warning for warning in warnings), warnings)
                self.assertEqual(server._design_check(case_qmd, mode, len(rendered.slides))["state"],
                                 "accepted_simple" if mode == "legacy" else "passed")

    def test_deck_update_rejects_invalid_saved_or_replacement_selection_before_writes(self):
        template_root = self.root / "templates"
        shutil.copytree(ROOT / "mcp" / "templates" / "company_blue",
                        template_root / "company_blue")
        basic_template = template_root / "company_blue" / "template.pptx"
        basic_deck_template = self.root / "basic-deck-template.pptx"
        shutil.copy2(basic_template, basic_deck_template)
        composite = self._composite_template()
        deck_root = self.root / "decks"
        cases = (
            ("saved_out_of_range", {"master_index": 9, "layout_index": 0}, None, composite),
            ("saved_name_mismatch", {"master_index": 1, "layout_index": 0,
                                      "master_name": "wrong"}, None, composite),
            ("saved_no_title", {"master_index": 1, "layout_index": 0}, None, composite),
            ("replacement_bad", {"master_index": 0, "layout_index": 0},
             {"master_index": 9, "layout_index": 0}, composite),
            # The template source accepts master 1, while the deck copy used by
            # rendering has only master 0. Validation must inspect this copy.
            ("deck_copy_differs_from_source", {"master_index": 1, "layout_index": 0}, None,
             basic_deck_template),
        )
        prs = Presentation(str(composite))
        no_title_index = next(i for i, layout in enumerate(prs.slide_masters[1].slide_layouts)
                              if not any(getattr(shape, "is_placeholder", False)
                                         and int(shape.placeholder_format.type) in (1, 3)
                                         for shape in layout.shapes))
        cases = tuple(
            (name, ({**selection, "layout_index": no_title_index}
                    if name == "saved_no_title" else selection), replacement, deck_template)
            for name, selection, replacement, deck_template in cases
        )
        shutil.copy2(composite, basic_template)
        with patch.object(server, "DECKS_ROOT", deck_root), \
             patch.object(server, "TEMPLATE_ROOT", template_root), \
             patch.object(server, "_run_render") as run_render:
            for name, saved_selection, replacement, deck_template in cases:
                with self.subTest(name=name):
                    deck_id = hashlib.md5(name.encode("ascii")).hexdigest()
                    deck_dir = deck_root / deck_id
                    deck_dir.mkdir(parents=True)
                    shutil.copy2(deck_template, deck_dir / "template.pptx")
                    qmd = deck_dir / "deck.qmd"
                    qmd.write_text("---\ntitle: Before\n---\n\n## Before\n", encoding="utf-8")
                    metadata_path = deck_dir / "deck.json"
                    metadata_path.write_text(json.dumps({
                        "deck_id": deck_id,
                        "template_id": "company_blue",
                        "template_selection": saved_selection,
                    }), encoding="utf-8")
                    pptx = deck_dir / "deck.pptx"
                    pptx.write_bytes(b"existing presentation bytes")
                    before = {path: path.read_bytes() for path in (qmd, metadata_path, pptx)}

                    response = server.deck_update(deck_id, "## After\n", template_selection=replacement)
                    payload = json.loads(response[0].text)
                    self.assertEqual(payload["status"], "failed")
                    self.assertIn("error", payload)
                    self.assertEqual({path: path.read_bytes() for path in before}, before)
            run_render.assert_not_called()

    def test_out_of_range_name_mismatch_and_missing_title_are_rejected(self):
        template = self._composite_template()
        prs = Presentation(str(template))
        with self.assertRaisesRegex(ValueError, "master_index.*out of range"):
            server._validate_template_selection("company_blue", {"master_index": 9, "layout_index": 0})
        good_index = next(i for i, layout in enumerate(prs.slide_masters[1].slide_layouts)
                          if any(getattr(shape, "is_placeholder", False)
                                 and int(shape.placeholder_format.type) in (1, 3)
                                 for shape in layout.shapes))
        with self.assertRaisesRegex(ValueError, "layout_name does not match"):
            from scripts.freeform_pptx import _selected_layouts
            _selected_layouts(prs, {"master_index": 1, "layout_index": good_index, "layout_name": "wrong"})
        no_title = next(i for i, layout in enumerate(prs.slide_masters[1].slide_layouts)
                        if not any(getattr(shape, "is_placeholder", False)
                                   and int(shape.placeholder_format.type) in (1, 3)
                                   for shape in layout.shapes))
        with self.assertRaisesRegex(ValueError, "no title placeholder"):
            _selected_layouts(prs, {"master_index": 1, "layout_index": no_title})

    def test_deck_selection_persists_replaces_and_clears(self):
        deck_root = self.root / "decks"
        template_root = self.root / "templates"
        shutil.copytree(ROOT / "mcp" / "templates" / "company_blue", template_root / "company_blue")
        with patch.object(server, "DECKS_ROOT", deck_root), \
             patch.object(server, "TEMPLATE_ROOT", template_root), \
             patch.object(server, "_run_render", side_effect=summary_response):
            created = server.deck_render("company_blue", "Selection", "Title", "Subtitle", "## One\n",
                                         template_selection={"master_index": 0, "layout_index": 1})
            payload = json.loads(created[0].text)
            deck_id = payload["deck_id"]
            deck_dir = next(deck_root.iterdir())
            metadata_path = deck_dir / "deck.json"
            self.assertEqual(json.loads(metadata_path.read_text())["template_selection"],
                             {"master_index": 0, "layout_index": 1})
            server.deck_update(deck_id, "## Two\n")
            self.assertEqual(json.loads(metadata_path.read_text())["template_selection"],
                             {"master_index": 0, "layout_index": 1})
            server.deck_update(deck_id, "## Three\n", template_selection={"master_index": 0, "layout_index": 2})
            self.assertEqual(json.loads(metadata_path.read_text())["template_selection"],
                             {"master_index": 0, "layout_index": 2})
            server.deck_update(deck_id, "## Four\n", template_selection={"clear": True})
            self.assertNotIn("template_selection", json.loads(metadata_path.read_text()))

    def test_invalid_render_selection_returns_failed_status_and_reason(self):
        deck_root = self.root / "decks"
        template_root = self.root / "templates"
        shutil.copytree(ROOT / "mcp" / "templates" / "company_blue", template_root / "company_blue")
        with patch.object(server, "DECKS_ROOT", deck_root), patch.object(server, "TEMPLATE_ROOT", template_root):
            response = server.deck_render("company_blue", "Bad selection", "Title", "Subtitle", "## One\n",
                                          template_selection={"master_index": 4, "layout_index": 0})
        payload = json.loads(response[0].text)
        self.assertEqual(payload["status"], "failed")
        self.assertIn("master_index 4 is out of range", payload["error"])
        self.assertFalse(deck_root.exists())

    def test_unknown_template_info_reports_measured_facts_and_unknown_roles(self):
        template_root = self.root / "templates"
        unknown = template_root / "user_material"
        shutil.copytree(ROOT / "mcp" / "templates" / "company_blue", unknown)
        template_path = unknown / "template.pptx"
        rewritten = self.root / "user-template.pptx"
        with zipfile.ZipFile(template_path, "r") as source, zipfile.ZipFile(rewritten, "w") as target:
            for item in source.infolist():
                data = source.read(item.filename)
                if item.filename.startswith("ppt/theme/") and item.filename.endswith(".xml"):
                    data = data.replace(b"4472C4", b"A1B2C3")
                target.writestr(item, data)
        shutil.move(rewritten, template_path)
        with patch.object(server, "TEMPLATE_ROOT", template_root):
            info = server._template_info("user_material")
        self.assertTrue(info["facts"]["masters"])
        self.assertIsNone(info["roles"]["semantic_styles"])
        self.assertIsNone(info["roles"]["standard_card_outline"])
        self.assertIn("reason", info["roles"])
        self.assertIsNone(info["standard_card_outline"])
        self.assertIsNone(info["semantic_styles"])
        self.assertIsNone(info["master"])
        self.assertIn("#A1B2C3", info["facts"]["theme_palette"].values())
        self.assertIsNone(info["layouts"])


if __name__ == "__main__":
    unittest.main()
