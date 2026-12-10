"""Regression tests for generated DOCX files."""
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


class DocxRegressionTest(unittest.TestCase):
    def build_docx(
        self,
        source: str,
        *,
        contents: bool = False,
        uppercase_level1: bool = False,
    ) -> ET.Element:
        with tempfile.TemporaryDirectory() as tmp_name:
            tmp = Path(tmp_name)
            config = yaml.safe_load((ROOT / "gost.yaml").read_text(encoding="utf-8"))
            config["contents"]["enabled"] = contents
            config["heading"]["uppercase_level1"] = uppercase_level1
            config_path = tmp / "gost.yaml"
            config_path.write_text(
                yaml.safe_dump(config, allow_unicode=True, sort_keys=False),
                encoding="utf-8",
            )
            source_path = tmp / "report.md"
            source_path.write_text(source, encoding="utf-8")
            output_dir = tmp / "out"
            subprocess.run(
                [
                    sys.executable,
                    str(ROOT / "build.py"),
                    str(source_path),
                    "--to",
                    "docx",
                    "--config",
                    str(config_path),
                    "--outdir",
                    str(output_dir),
                ],
                check=True,
                capture_output=True,
                text=True,
            )
            with zipfile.ZipFile(output_dir / "report.docx") as document:
                return ET.fromstring(document.read("word/document.xml"))

    def test_colliding_figure_labels_get_distinct_bookmark_names(self):
        image = (ROOT / "example" / "img" / "signal.png").as_uri()
        document = self.build_docx(
            "---\ntitle_page: false\n---\n\n"
            "![First]({image}){{#fig:a-b width=30%}}\n\n"
            "![Second]({image}){{#fig:a_b width=30%}}\n".format(image=image)
        )
        names = [
            bookmark.get(f"{{{W}}}name")
            for bookmark in document.findall(f".//{{{W}}}bookmarkStart")
            if (bookmark.get(f"{{{W}}}name") or "").startswith("fig_")
        ]

        self.assertEqual(2, len(names))
        self.assertEqual(2, len(set(names)))

    def test_repeated_unnumbered_headings_get_distinct_toc_pages(self):
        document = self.build_docx(
            "---\ntitle_page: false\n---\n\n"
            "# [-] Введение\n\nПервый текст.\n\n"
            "# [-] Введение\n\nВторой текст.\n",
            contents=True,
        )
        pages = []
        for paragraph in document.findall(f".//{{{W}}}p"):
            text = "".join(node.text or "" for node in paragraph.findall(f".//{{{W}}}t"))
            if not text.startswith("Введение"):
                continue
            for field in paragraph.findall(f".//{{{W}}}fldSimple"):
                instruction = field.get(f"{{{W}}}instr") or ""
                if instruction.strip().startswith("PAGEREF"):
                    value = "".join(node.text or "" for node in field.findall(f".//{{{W}}}t"))
                    pages.append(int(value))

        self.assertEqual([2, 3], pages)

    def test_toc_ignores_body_text_that_matches_a_later_heading(self):
        document = self.build_docx(
            "---\ntitle_page: false\n---\n\n"
            "# First\n\nIntroduction\n\n"
            "# [-] Introduction\n\nSecond section text.\n",
            contents=True,
        )
        pages = []
        for paragraph in document.findall(f".//{{{W}}}p"):
            text = "".join(node.text or "" for node in paragraph.findall(f".//{{{W}}}t"))
            if not text.startswith("Introduction"):
                continue
            for field in paragraph.findall(f".//{{{W}}}fldSimple"):
                instruction = field.get(f"{{{W}}}instr") or ""
                if instruction.strip().startswith("PAGEREF"):
                    value = "".join(node.text or "" for node in field.findall(f".//{{{W}}}t"))
                    pages.append(int(value))

        self.assertEqual([3], pages)

    def test_uppercase_level1_changes_first_level_heading_text(self):
        document = self.build_docx(
            "---\ntitle_page: false\n---\n\n# Mixed Case Heading\n",
            uppercase_level1=True,
        )
        text = "\n".join(
            "".join(node.text or "" for node in paragraph.findall(f".//{{{W}}}t"))
            for paragraph in document.findall(f".//{{{W}}}p")
        )

        self.assertIn("MIXED CASE HEADING", text)


if __name__ == "__main__":
    unittest.main()
