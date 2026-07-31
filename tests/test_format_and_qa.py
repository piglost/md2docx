from __future__ import annotations

import importlib.util
from pathlib import Path
import tempfile
import unittest
import zipfile

from lxml import etree


ROOT = Path(__file__).resolve().parents[1]
SCRIPT = (
    ROOT
    / "skills"
    / "format-cn-law-paper"
    / "scripts"
    / "format_and_qa.py"
)
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W = lambda tag: f"{{{W_NS}}}{tag}"


def load_module():
    spec = importlib.util.spec_from_file_location("format_and_qa_under_test", SCRIPT)
    module = importlib.util.module_from_spec(spec)
    assert spec.loader is not None
    spec.loader.exec_module(module)
    return module


format_and_qa = load_module()


class FormatAndQaTests(unittest.TestCase):
    def test_repository_converter_is_the_default_backend(self):
        self.assertEqual(format_and_qa.DEFAULT_MD2DOCX, ROOT / "md2docx.py")

    def test_nested_officecli_payload_counts_are_read(self):
        validation = {
            "success": False,
            "data": {"count": 2, "errors": [{"id": 1}, {"id": 2}]},
        }
        issues = {
            "success": True,
            "data": {"count": 1, "issues": [{"message": "example"}]},
        }
        self.assertEqual(format_and_qa.validation_error_count(validation), 2)
        self.assertEqual(format_and_qa.issue_count(issues), 1)

    def test_sheke_abstract_spacing_is_an_expected_issue(self):
        issue = {
            "message": "Consecutive spaces",
            "context": "摘  要：",
        }
        self.assertTrue(
            format_and_qa.is_expected_journal_issue(issue, "sheke")
        )
        self.assertFalse(
            format_and_qa.is_expected_journal_issue(issue, "faxue")
        )

    def test_normalizer_repairs_known_ooxml_sequence_errors(self):
        document_xml = f"""<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="{W_NS}">
  <w:body>
    <w:p>
      <w:r>
        <w:rPr><w:sz w:val="22"/><w:color w:val="000000"/></w:rPr>
        <w:t>正文</w:t>
      </w:r>
      <w:pPr/><w:pPr/>
    </w:p>
    <w:sectPr><w:pgSz/><w:headerReference/></w:sectPr>
  </w:body>
</w:document>
""".encode()
        styles_xml = f"""<?xml version="1.0" encoding="UTF-8"?>
<w:styles xmlns:w="{W_NS}">
  <w:style w:type="table" w:styleId="Table">
    <w:basedOn w:val="TableNormal"/>
  </w:style>
</w:styles>
""".encode()

        with tempfile.TemporaryDirectory() as temporary:
            docx = Path(temporary) / "sample.docx"
            with zipfile.ZipFile(docx, "w") as archive:
                archive.writestr("word/document.xml", document_xml)
                archive.writestr("word/styles.xml", styles_xml)

            self.assertEqual(
                format_and_qa.normalize_ooxml_child_order(docx),
                2,
            )

            with zipfile.ZipFile(docx) as archive:
                document = etree.fromstring(archive.read("word/document.xml"))
                styles = etree.fromstring(archive.read("word/styles.xml"))

            paragraph = document.find(f".//{W('p')}")
            self.assertIsNotNone(paragraph)
            self.assertEqual(
                [etree.QName(child).localname for child in paragraph],
                ["pPr", "r"],
            )

            run_properties = document.find(f".//{W('rPr')}")
            self.assertIsNotNone(run_properties)
            self.assertEqual(
                [etree.QName(child).localname for child in run_properties],
                ["color", "sz"],
            )

            section_properties = document.find(f".//{W('sectPr')}")
            self.assertIsNotNone(section_properties)
            self.assertEqual(
                [etree.QName(child).localname for child in section_properties],
                ["headerReference", "pgSz"],
            )
            self.assertIsNone(styles.find(f".//{W('basedOn')}"))


if __name__ == "__main__":
    unittest.main()
