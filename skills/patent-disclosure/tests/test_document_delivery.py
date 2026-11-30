"""Observable checks for template fidelity, native graphs and math coverage."""
from __future__ import annotations

import base64
from pathlib import Path
import sys
import tempfile
import unittest

from docx import Document
from lxml import etree as ET

TOOLS = Path(__file__).resolve().parents[1]/"tools"
sys.path.insert(0, str(TOOLS))
from check_docx_delivery import audit, math_inventory
from fill_docx_template import fill_template, package, paragraph_text
from md_to_docx import convert_md_to_docx
from word_native_diagram import NS, add_diagram, validate_plan


def plan():
    return {
        "width": 400, "height": 220, "start": "S1",
        "nodes": [
            {"id": "S1", "text": "S1 获取数据", "x": 130, "y": 10, "w": 140, "h": 40},
            {"id": "S2", "text": "S2 是否满足\n条件", "kind": "decision", "x": 120, "y": 85, "w": 160, "h": 60},
            {"id": "S3", "text": "S3 输出结果", "kind": "terminal", "x": 130, "y": 180, "w": 140, "h": 35},
        ],
        "edges": [
            {"source": "S1", "target": "S2"},
            {"source": "S2", "target": "S3", "label": "是", "label_box": [215, 148, 35, 22]},
            {"source": "S2", "target": "S1", "source_site": "left", "target_site": "left", "points": [[60, 115], [60, 30]], "label": "否", "label_box": [15, 65, 35, 22]},
        ],
    }


class DeliveryTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.base = Path(self.tmp.name)
        self.template = self.base/"template.docx"
        self.output = self.base/"output.docx"

    def template_doc(self):
        doc = Document()
        doc.sections[0].header.paragraphs[0].text = "固定页眉"
        doc.sections[0].footer.paragraphs[0].text = "固定页脚"
        doc.add_paragraph("固定说明", style="Heading 1")
        doc.add_paragraph("技术方案说明")
        doc.add_paragraph("{{附图}}")
        table = doc.add_table(rows=1, cols=1)
        table.cell(0, 0).text = "{{效果}}"
        doc.save(self.template)
        return doc

    def test_fixed_package_parts_and_paragraphs_survive(self):
        self.template_doc()
        spec = {"slots": [
            {"anchor": {"text": "技术方案说明"}, "markdown": "采用预设条件处理输入。"},
            {"anchor": {"text": "{{效果}}"}, "position": "replace", "markdown": "减少重复处理。"},
        ]}
        result = fill_template(self.template, spec, self.output)
        before, after = package(self.template), package(self.output)
        self.assertEqual(result["changed_parts"], ["word/document.xml"])
        for name, data in before.items():
            if name != "word/document.xml":
                self.assertEqual(data, after[name], name)
        b, a = ET.fromstring(before["word/document.xml"]), ET.fromstring(after["word/document.xml"])
        for p in b.xpath(".//w:p", namespaces=NS):
            if paragraph_text(p) != "{{效果}}":
                matches = [n for n in a.xpath(".//w:p", namespaces=NS) if paragraph_text(n) == paragraph_text(p)]
                self.assertTrue(any(ET.tostring(n, method="c14n") == ET.tostring(p, method="c14n") for n in matches))
        self.assertIn("减少重复处理。", Document(self.output).tables[0].cell(0, 0).text)

    def test_anchors_resolve_before_insertion(self):
        self.template_doc()
        fill_template(self.template, {"slots": [
            {"anchor": {"text": "技术方案说明"}, "markdown": "{{附图}}"},
            {"anchor": {"text": "{{附图}}"}, "position": "replace", "markdown": "实际图位置"},
        ]}, self.output)
        self.assertEqual([p.text for p in Document(self.output).paragraphs],
                         ["固定说明", "技术方案说明", "{{附图}}", "实际图位置"])

    def test_ambiguous_anchor_requires_occurrence(self):
        doc = Document()
        doc.add_paragraph("说明")
        doc.add_paragraph("说明")
        doc.save(self.template)
        with self.assertRaisesRegex(ValueError, "one match"):
            fill_template(self.template, {"slots": [{"anchor": {"text": "说明"}, "markdown": "内容"}]}, self.output)
        self.assertFalse(self.output.exists())
        fill_template(self.template, {"slots": [{"anchor": {"text": "说明", "occurrence": 2}, "markdown": "内容"}]}, self.output)
        self.assertEqual(Document(self.output).paragraphs[-1].text, "内容")

    def test_import_images_numbering_and_math_without_changing_existing_resources(self):
        self.template_doc()
        (self.base/"test.png").write_bytes(base64.b64decode(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+aC1sAAAAASUVORK5CYII="))
        md = "参数为 $x$。\n\n1. 第一项\n2. 第二项\n\n| 符号 | 含义 |\n|---|---|\n| $y$ | 输出 |\n\n![图](test.png)"
        before = package(self.template)
        fill_template(self.template, {"slots": [{"anchor": {"text": "技术方案说明"}, "markdown": md}]}, self.output, self.base)
        after = package(self.output)
        doc = Document(self.output)
        self.assertEqual(len(doc.inline_shapes), 1)
        self.assertEqual(audit(self.output, expected_math=2)["errors"], [])
        self.assertEqual(before["word/header1.xml"], after["word/header1.xml"])
        old_nums = ET.fromstring(before["word/numbering.xml"])
        new_nums = ET.fromstring(after["word/numbering.xml"])
        for node in old_nums:
            self.assertTrue(any(ET.tostring(n, method="c14n") == ET.tostring(node, method="c14n") for n in new_nums))
        root = ET.fromstring(after["word/document.xml"])
        rels = ET.fromstring(after["word/_rels/document.xml.rels"])
        rid = root.xpath('.//*[local-name()="blip"]')[0].get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed")
        self.assertTrue(any(r.get("Id") == rid for r in rels))

    def test_native_diagram_import_has_unique_drawing_ids(self):
        doc = Document()
        add_diagram(doc, plan())
        doc.add_paragraph("{{附图}}")
        doc.save(self.template)
        source = Document()
        add_diagram(source, plan())
        source.save(self.base/"diagram.docx")
        fill_template(self.template, {"slots": [{"anchor": {"text": "{{附图}}"}, "position": "replace", "docx_file": "diagram.docx"}]}, self.output, self.base)
        report = audit(self.output, native_diagrams=2)
        self.assertEqual(report["errors"], [])
        root = ET.fromstring(package(self.output)["word/document.xml"])
        tags = {"{%s}docPr" % NS["wp"], "{%s}cNvPr" % NS["wps"]}
        ids = [n.get("id") for n in root.iter() if n.tag in tags]
        self.assertEqual(len(ids), len(set(ids)))

    def test_inline_display_table_math_and_source_accents_are_editable(self):
        md = "输入为 $x$，估计值为 \\(\\hat{x}\\)。\n\n\\[y=x+1\\]\n\n| 符号 | 含义 |\n|---|---|\n| $y$ | 输出 |"
        convert_md_to_docx(md, self.base).save(self.output)
        inventory, _ = math_inventory(md)
        self.assertEqual(len(inventory), 4)
        self.assertEqual(audit(self.output, md)["errors"], [])
        self.assertEqual(sum(i["kind"] == "display" for i in inventory), 1)

    def test_fallback_is_detected_as_missing_editable_math(self):
        md = "参数 $x$。"
        convert_md_to_docx(md, self.base, prefer_omml=False).save(self.output)
        self.assertFalse(audit(self.output, md)["structural_ok"])

    def test_math_scan_ignores_fenced_code_comments_and_urls(self):
        md = "参数 $x$。\n\n"+"\x60\x60\x60python\nvalue = '$a$'\n\x60\x60\x60\n<!-- $z$ -->\n[链接](https://example.org/$c$)"
        self.assertEqual(len(math_inventory(md)[0]), 1)

    def test_possible_uncovered_symbol_is_located(self):
        md = "参数 $x$。\n输出 y 满足约束。"
        convert_md_to_docx(md, self.base).save(self.output)
        result = audit(self.output, md, [{"symbol": "x", "meaning_zh": "输入"}, {"symbol": "y", "meaning_zh": "输出"}])
        self.assertTrue(any(i.get("text") == "y" and i["line"] == 2 for i in result["review"]))

    def test_unmarked_greek_and_subscript_symbols_are_review_candidates(self):
        md = "参数为 α，输入为 x_t。"
        convert_md_to_docx(md, self.base).save(self.output)
        result = audit(self.output, md)
        candidates = {i.get("text") for i in result["review"]}
        self.assertIn("α", candidates)
        self.assertIn("x_t", candidates)

    def test_native_shapes_connection_endpoints_and_labels(self):
        doc = Document()
        add_diagram(doc, plan())
        doc.save(self.output)
        root = ET.fromstring(package(self.output)["word/document.xml"])
        self.assertEqual(audit(self.output, native_diagrams=1)["errors"], [])
        cn = list(root.iter("{%s}cNvCnPr" % NS["wps"]))
        self.assertEqual(len(cn), 5)
        self.assertEqual(sum(len(n.findall("{%s}stCxn" % NS["a"])) for n in cn), 3)
        self.assertEqual(sum(len(n.findall("{%s}endCxn" % NS["a"])) for n in cn), 3)
        text = "".join(root.xpath(".//w:t/text()", namespaces=NS))
        self.assertIn("是否满足条件", text)
        self.assertIn("否", text)

    def test_invalid_graphs_are_reported(self):
        for mutate in (
            lambda p: p["nodes"][1].update(id="S1"),
            lambda p: p["edges"][0].update(target="missing"),
            lambda p: p["edges"][1].pop("label_box"),
            lambda p: p["nodes"][0].update(x=390),
            lambda p: p.update(edges=[]),
        ):
            candidate = plan()
            mutate(candidate)
            self.assertTrue(validate_plan(candidate))


if __name__ == "__main__":
    unittest.main()
