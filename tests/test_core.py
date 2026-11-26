"""docx_core 的单元测试：不需要 Word，用最小可用的 docx 包验证读写逻辑。

运行：python -m unittest discover -s tests -v
"""

from __future__ import annotations

import os
import sys
import tempfile
import unittest
import zipfile

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from docx_core import DocxTextEditor, rewrite_fragment, scan_paragraphs  # noqa: E402

CONTENT_TYPES = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>"""

RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>"""

DOCUMENT = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
<w:body>
<w:p>
<w:pPr><w:pStyle w:val="Heading1"/></w:pPr>
<w:r><w:rPr><w:b/></w:rPr><w:t>第一章</w:t></w:r>
<w:r><w:t xml:space="preserve"> 概述</w:t></w:r>
</w:p>
<w:p>
<w:r><w:rPr><w:b/></w:rPr><w:t>海绵</w:t></w:r>
<w:r><w:t>城市雨水</w:t></w:r>
<w:r><w:rPr><w:i/></w:rPr><w:t>控制利用</w:t></w:r>
</w:p>
<w:p/>
<w:tbl>
<w:tr><w:tc><w:p><w:r><w:t>表格里的段落</w:t></w:r></w:p></w:tc></w:tr>
</w:tbl>
<w:p>
<w:r><w:t>A &amp; B &lt; C</w:t></w:r>
</w:p>
<w:p>
<w:r><w:t xml:space="preserve"> 两头有空格 </w:t></w:r>
</w:p>
<w:sectPr/>
</w:body>
</w:document>"""


def build_docx(path: str, document: str = DOCUMENT) -> None:
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", CONTENT_TYPES)
        zf.writestr("_rels/.rels", RELS)
        zf.writestr("word/document.xml", document)


class TestScan(unittest.TestCase):
    def test_scans_outer_paragraphs_only(self):
        xml = DOCUMENT.encode("utf-8")
        spans = scan_paragraphs(xml)
        self.assertEqual(len(spans), 6)
        fragments = [xml[s:e].decode("utf-8") for s, e in spans]
        self.assertTrue(fragments[0].startswith("<w:p>"))
        self.assertTrue(fragments[0].endswith("</w:p>"))
        # 空段落是自闭合标签，必须完整切出 <w:p/>，不能吞掉后面的 <w:tbl>
        self.assertEqual(fragments[2], "<w:p/>")
        for frag in fragments:
            self.assertTrue(frag.startswith("<w:p"))
            self.assertTrue(frag.endswith("</w:p>") or frag.endswith("/>"))


class TestRewriteFragment(unittest.TestCase):
    def test_spanning_runs_keeps_prefix_format(self):
        frag = (
            "<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>海绵</w:t></w:r>"
            "<w:r><w:t>城市雨水</w:t></w:r>"
            "<w:r><w:rPr><w:i/></w:rPr><w:t>控制利用</w:t></w:r></w:p>"
        )
        out = rewrite_fragment(frag, "海绵城市雨水控制与利用")
        self.assertIn("<w:b/>", out)
        self.assertIn("<w:i/>", out)
        joined = "".join(
            __import__("html").unescape(m.group(2) or "")
            for m in __import__("re").finditer(
                r"<w:t([^>]*?)(?:/>|>(.*?)</w:t>)", out, __import__("re").DOTALL
            )
        )
        self.assertEqual(joined, "海绵城市雨水控制与利用")

    def test_append_to_empty_paragraph(self):
        out = rewrite_fragment("<w:p/>", "新增内容")
        self.assertTrue(out.startswith("<w:p>"))
        self.assertTrue(out.endswith("</w:p>"))
        self.assertIn("新增内容", out)

    def test_special_characters_are_escaped(self):
        out = rewrite_fragment("<w:p><w:r><w:t>old</w:t></w:r></w:p>", "A & B < C > D")
        self.assertIn("&amp;", out)
        self.assertIn("&lt;", out)
        self.assertNotIn("A & B", out)

    def test_whitespace_gets_preserve_flag(self):
        out = rewrite_fragment("<w:p><w:r><w:t>x</w:t></w:r></w:p>", " 前后有空格 ")
        self.assertIn('xml:space="preserve"', out)


class TestDocxEditor(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.path = os.path.join(self.tmp.name, "demo.docx")
        build_docx(self.path)

    def tearDown(self):
        self.tmp.cleanup()

    def test_read_paragraphs(self):
        doc = DocxTextEditor(self.path)
        self.assertEqual(doc.paragraph_count, 6)
        self.assertEqual(doc.text_of(0), "第一章 概述")
        self.assertEqual(doc.text_of(1), "海绵城市雨水控制利用")
        self.assertEqual(doc.text_of(2), "")
        self.assertEqual(doc.text_of(3), "表格里的段落")
        self.assertEqual(doc.text_of(4), "A & B < C")
        self.assertEqual(doc.text_of(5), " 两头有空格 ")
        self.assertEqual(doc.paragraphs[0].style, "标题1")

    def test_edit_save_and_reload(self):
        doc = DocxTextEditor(self.path)
        doc.set_text(1, "海绵城市雨水控制与利用")
        doc.set_text(2, "补上的段落")
        doc.save()

        reloaded = DocxTextEditor(self.path)
        self.assertEqual(reloaded.text_of(1), "海绵城市雨水控制与利用")
        self.assertEqual(reloaded.text_of(2), "补上的段落")
        self.assertEqual(reloaded.text_of(3), "表格里的段落")
        self.assertEqual(reloaded.changed_count, 0)

    def test_untouched_parts_are_byte_identical(self):
        with zipfile.ZipFile(self.path) as zf:
            before = {n: zf.read(n) for n in zf.namelist()}

        doc = DocxTextEditor(self.path)
        doc.set_text(4, "改过的内容")
        doc.save()

        with zipfile.ZipFile(self.path) as zf:
            after = {n: zf.read(n) for n in zf.namelist()}
        self.assertEqual(sorted(before), sorted(after))
        for name in before:
            if name != "word/document.xml":
                self.assertEqual(before[name], after[name], name)
        self.assertNotEqual(before["word/document.xml"], after["word/document.xml"])

    def test_no_edit_keeps_xml_untouched(self):
        doc = DocxTextEditor(self.path)
        self.assertEqual(doc.render_xml(), doc._source_xml)

    def test_revert_all(self):
        doc = DocxTextEditor(self.path)
        doc.set_text(1, "临时改动")
        self.assertEqual(doc.changed_count, 1)
        doc.set_text(1, "海绵城市雨水控制利用")
        self.assertEqual(doc.changed_count, 0)

    def test_save_as_copy(self):
        doc = DocxTextEditor(self.path)
        doc.set_text(0, "第一章 总则")
        target = os.path.join(self.tmp.name, "copy.docx")
        doc.save(target)
        self.assertTrue(os.path.exists(target))
        self.assertEqual(DocxTextEditor(target).text_of(0), "第一章 总则")
        # 原文件不应被改
        self.assertEqual(DocxTextEditor(self.path).text_of(0), "第一章 概述")

    def test_reject_non_docx(self):
        bad = os.path.join(self.tmp.name, "bad.docx")
        with open(bad, "w", encoding="utf-8") as fh:
            fh.write("not a zip")
        with self.assertRaises(ValueError):
            DocxTextEditor(bad)


if __name__ == "__main__":
    unittest.main(verbosity=2)
