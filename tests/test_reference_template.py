"""Tests for isolated DOCX reference templates."""
import hashlib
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


class ReferenceTemplateTest(unittest.TestCase):
    def test_custom_config_keeps_tracked_template_unchanged(self):
        reference = ROOT / "templates" / "reference.docx"
        original = reference.read_bytes()
        original_hash = hashlib.sha256(original).hexdigest()

        try:
            with tempfile.TemporaryDirectory() as tmp_name:
                tmp = Path(tmp_name)
                config_data = yaml.safe_load((ROOT / "gost.yaml").read_text(encoding="utf-8"))
                config_data["font"]["size_pt"] = 15
                config_data["contents"]["enabled"] = False
                config = tmp / "custom.yaml"
                config.write_text(
                    yaml.safe_dump(config_data, allow_unicode=True, sort_keys=False),
                    encoding="utf-8",
                )
                source = tmp / "report.md"
                source.write_text("---\ntitle_page: false\n---\n\n# Test\n", encoding="utf-8")
                output_dir = tmp / "out"

                subprocess.run(
                    [
                        sys.executable,
                        str(ROOT / "build.py"),
                        str(source),
                        "--config",
                        str(config),
                        "--outdir",
                        str(output_dir),
                    ],
                    check=True,
                    capture_output=True,
                    text=True,
                )

                self.assertEqual(original_hash, hashlib.sha256(reference.read_bytes()).hexdigest())
                with zipfile.ZipFile(output_dir / "report.docx") as document:
                    styles = ET.fromstring(document.read("word/styles.xml"))
                normal = next(
                    style
                    for style in styles.findall(w("style"))
                    if style.get(w("styleId")) == "Normal"
                )
                size = normal.find(f"{w('rPr')}/{w('sz')}")
                assert size is not None
                self.assertEqual("30", size.get(w("val")))
        finally:
            reference.write_bytes(original)


if __name__ == "__main__":
    unittest.main()
