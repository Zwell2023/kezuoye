import tempfile
import unittest
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn
from make_template import save


class TemplateTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.path = Path(tmp.name) / "练习.docx"

    def test_short(self):
        save("homework", self.path)
        doc = Document(self.path)
        self.assertFalse(any(p.paragraph_format.page_break_before for p in doc.paragraphs))
        self.assertEqual(doc.paragraphs[-1].paragraph_format.line_spacing.pt, 22)
        self.assertEqual(doc.paragraphs[-1].paragraph_format.first_line_indent.pt, 24)
        self.assertAlmostEqual(doc.sections[0].left_margin.cm, 2.8, places=2)
        self.assertEqual(doc.paragraphs[0].runs[0].font.size.pt, 16)

    def test_report(self):
        save("report", self.path)
        doc = Document(self.path)
        self.assertTrue(doc.paragraphs[2].paragraph_format.page_break_before)
        self.assertEqual(doc.paragraphs[5].style.name, "Heading 3")
        self.assertEqual(doc.paragraphs[5].runs[0].font.size.pt, 14)
        self.assertEqual(doc.paragraphs[1].runs[0]._r.rPr.rFonts.get(qn("w:eastAsia")), "宋体")
        self.assertIn('instr="PAGE"', doc.sections[0].footer._element.xml)

    def test_existing_file(self):
        self.path.write_bytes(b"original")
        with self.assertRaises(FileExistsError):
            save("report", self.path)
        self.assertEqual(self.path.read_bytes(), b"original")

    def test_wrong_extension(self):
        with self.assertRaises(ValueError):
            save("homework", self.path.with_suffix(".pdf"))
