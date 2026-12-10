"""Tests for DOCX semantic validation."""
import subprocess
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

import yaml


ROOT = Path(__file__).resolve().parents[1]
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def w(tag: str) -> str:
    return f"{{{W}}}{tag}"


class DocxValidationTest(unittest.TestCase):
    def build_docx(self, directory: Path) -> tuple[Path, subprocess.CompletedProcess]:
        config = yaml.safe_load((ROOT / "gost.yaml").read_text(encoding="utf-8"))
        config["contents"]["enabled"] = False
        config_path = directory / "gost.yaml"
        config_path.write_text(
            yaml.safe_dump(config, allow_unicode=True, sort_keys=False),
            encoding="utf-8",
        )
        source = directory / "report.md"
        source.write_text("---\ntitle_page: false\n---\n\n# Test\n", encoding="utf-8")
        output = directory / "out"
        result = subprocess.run(
            [
                sys.executable,
                str(ROOT / "build.py"),
                str(source),
                "--config",
                str(config_path),
                "--outdir",
                str(output),
            ],
            check=True,
            capture_output=True,
            text=True,
        )
        return output / "report.docx", result

    def run_validator(self, docx: Path) -> subprocess.CompletedProcess:
        return subprocess.run(
            [sys.executable, str(ROOT / "scripts" / "validate_docx.py"), str(docx)],
            capture_output=True,
            text=True,
        )

    def test_accepts_generated_document(self):
        with tempfile.TemporaryDirectory() as tmp_name:
            docx, _ = self.build_docx(Path(tmp_name))
            result = self.run_validator(docx)

        self.assertEqual(0, result.returncode, result.stderr)
        self.assertIn("DOCX validation: OK", result.stdout)

    def test_rejects_ref_field_without_bookmark(self):
        with tempfile.TemporaryDirectory() as tmp_name:
            docx, _ = self.build_docx(Path(tmp_name))
            with zipfile.ZipFile(docx) as source:
                parts = {item.filename: source.read(item.filename) for item in source.infolist()}
            root = ET.fromstring(parts["word/document.xml"])
            body = root.find(w("body"))
            assert body is not None
            paragraph = ET.Element(w("p"))
            field = ET.SubElement(paragraph, w("fldSimple"))
            field.set(w("instr"), " REF absent \\h ")
            body.insert(0, paragraph)
            parts["word/document.xml"] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
            with zipfile.ZipFile(docx, "w", zipfile.ZIP_DEFLATED) as target:
                for name, data in parts.items():
                    target.writestr(name, data)
            result = self.run_validator(docx)

        self.assertNotEqual(0, result.returncode)
        self.assertIn("missing REF target 'absent'", result.stderr)

    def test_rejects_internal_hyperlink_without_bookmark(self):
        with tempfile.TemporaryDirectory() as tmp_name:
            docx, _ = self.build_docx(Path(tmp_name))
            with zipfile.ZipFile(docx) as source:
                parts = {item.filename: source.read(item.filename) for item in source.infolist()}
            root = ET.fromstring(parts["word/document.xml"])
            body = root.find(w("body"))
            assert body is not None
            paragraph = ET.Element(w("p"))
            hyperlink = ET.SubElement(paragraph, w("hyperlink"))
            hyperlink.set(w("anchor"), "absent")
            body.insert(0, paragraph)
            parts["word/document.xml"] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
            with zipfile.ZipFile(docx, "w", zipfile.ZIP_DEFLATED) as target:
                for name, data in parts.items():
                    target.writestr(name, data)
            result = self.run_validator(docx)

        self.assertNotEqual(0, result.returncode)
        self.assertIn("missing hyperlink target 'absent'", result.stderr)

    def test_rejects_leaked_toc_page_marker(self):
        with tempfile.TemporaryDirectory() as tmp_name:
            docx, _ = self.build_docx(Path(tmp_name))
            with zipfile.ZipFile(docx) as source:
                parts = {item.filename: source.read(item.filename) for item in source.infolist()}
            root = ET.fromstring(parts["word/document.xml"])
            body = root.find(w("body"))
            assert body is not None
            paragraph = ET.Element(w("p"))
            run = ET.SubElement(paragraph, w("r"))
            ET.SubElement(run, w("t")).text = "MD2GOST_TOC_1"
            body.insert(0, paragraph)
            parts["word/document.xml"] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
            with zipfile.ZipFile(docx, "w", zipfile.ZIP_DEFLATED) as target:
                for name, data in parts.items():
                    target.writestr(name, data)
            result = self.run_validator(docx)

        self.assertNotEqual(0, result.returncode)
        self.assertIn("unremoved TOC page marker", result.stderr)

    def test_build_reports_semantic_validation_success(self):
        with tempfile.TemporaryDirectory() as tmp_name:
            _, result = self.build_docx(Path(tmp_name))

        self.assertIn("DOCX validation: OK", result.stdout)


if __name__ == "__main__":
    unittest.main()
