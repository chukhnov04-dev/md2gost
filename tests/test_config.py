"""Tests for configuration validation."""
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

import yaml


ROOT = Path(__file__).resolve().parents[1]


class ConfigurationValidationTest(unittest.TestCase):
    def test_rejects_non_mapping_configuration_without_traceback(self):
        with tempfile.TemporaryDirectory() as tmp_name:
            tmp = Path(tmp_name)
            source = tmp / "report.md"
            source.write_text("# Test\n", encoding="utf-8")
            config = tmp / "invalid.yaml"
            config.write_text("[]\n", encoding="utf-8")

            result = subprocess.run(
                [
                    sys.executable,
                    str(ROOT / "build.py"),
                    str(source),
                    "--config",
                    str(config),
                ],
                capture_output=True,
                text=True,
            )

        self.assertNotEqual(0, result.returncode)
        self.assertIn("invalid configuration: root must be a mapping", result.stderr)
        self.assertNotIn("Traceback", result.stderr)

    def test_reports_missing_required_section(self):
        with tempfile.TemporaryDirectory() as tmp_name:
            tmp = Path(tmp_name)
            source = tmp / "report.md"
            source.write_text("# Test\n", encoding="utf-8")
            config = tmp / "invalid.yaml"
            config.write_text("document: {}\n", encoding="utf-8")

            result = subprocess.run(
                [
                    sys.executable,
                    str(ROOT / "build.py"),
                    str(source),
                    "--config",
                    str(config),
                ],
                capture_output=True,
                text=True,
            )

        self.assertNotEqual(0, result.returncode)
        self.assertIn("invalid configuration: missing required section 'font'", result.stderr)
        self.assertNotIn("Traceback", result.stderr)

    def test_reports_missing_required_setting(self):
        with tempfile.TemporaryDirectory() as tmp_name:
            tmp = Path(tmp_name)
            source = tmp / "report.md"
            source.write_text("# Test\n", encoding="utf-8")
            config_data = yaml.safe_load((ROOT / "gost.yaml").read_text(encoding="utf-8"))
            del config_data["font"]["family"]
            config = tmp / "invalid.yaml"
            config.write_text(
                yaml.safe_dump(config_data, allow_unicode=True, sort_keys=False),
                encoding="utf-8",
            )

            result = subprocess.run(
                [
                    sys.executable,
                    str(ROOT / "build.py"),
                    str(source),
                    "--config",
                    str(config),
                ],
                capture_output=True,
                text=True,
            )

        self.assertNotEqual(0, result.returncode)
        self.assertIn("invalid configuration: missing required setting 'font.family'", result.stderr)
        self.assertNotIn("Traceback", result.stderr)

    def test_rejects_invalid_footer_alignment(self):
        with tempfile.TemporaryDirectory() as tmp_name:
            tmp = Path(tmp_name)
            source = tmp / "report.md"
            source.write_text("# Test\n", encoding="utf-8")
            config_data = yaml.safe_load((ROOT / "gost.yaml").read_text(encoding="utf-8"))
            config_data["footer"]["page_number_align"] = "diagonal"
            config = tmp / "invalid.yaml"
            config.write_text(
                yaml.safe_dump(config_data, allow_unicode=True, sort_keys=False),
                encoding="utf-8",
            )

            result = subprocess.run(
                [
                    sys.executable,
                    str(ROOT / "build.py"),
                    str(source),
                    "--config",
                    str(config),
                ],
                capture_output=True,
                text=True,
            )

        self.assertNotEqual(0, result.returncode)
        self.assertIn(
            "invalid configuration: footer.page_number_align must be one of: left, center, right",
            result.stderr,
        )
        self.assertNotIn("Traceback", result.stderr)

    def test_rejects_non_numeric_font_size(self):
        with tempfile.TemporaryDirectory() as tmp_name:
            tmp = Path(tmp_name)
            source = tmp / "report.md"
            source.write_text("# Test\n", encoding="utf-8")
            config_data = yaml.safe_load((ROOT / "gost.yaml").read_text(encoding="utf-8"))
            config_data["font"]["size_pt"] = "large"
            config = tmp / "invalid.yaml"
            config.write_text(
                yaml.safe_dump(config_data, allow_unicode=True, sort_keys=False),
                encoding="utf-8",
            )

            result = subprocess.run(
                [
                    sys.executable,
                    str(ROOT / "build.py"),
                    str(source),
                    "--config",
                    str(config),
                ],
                capture_output=True,
                text=True,
            )

        self.assertNotEqual(0, result.returncode)
        self.assertIn("invalid configuration: font.size_pt must be a number", result.stderr)
        self.assertNotIn("Traceback", result.stderr)

    def test_rejects_non_boolean_paragraph_justification(self):
        with tempfile.TemporaryDirectory() as tmp_name:
            tmp = Path(tmp_name)
            source = tmp / "report.md"
            source.write_text("# Test\n", encoding="utf-8")
            config_data = yaml.safe_load((ROOT / "gost.yaml").read_text(encoding="utf-8"))
            config_data["paragraph"]["justify"] = "yes"
            config = tmp / "invalid.yaml"
            config.write_text(
                yaml.safe_dump(config_data, allow_unicode=True, sort_keys=False),
                encoding="utf-8",
            )

            result = subprocess.run(
                [
                    sys.executable,
                    str(ROOT / "build.py"),
                    str(source),
                    "--config",
                    str(config),
                ],
                capture_output=True,
                text=True,
            )

        self.assertNotEqual(0, result.returncode)
        self.assertIn("invalid configuration: paragraph.justify must be a boolean", result.stderr)
        self.assertNotIn("Traceback", result.stderr)

    def test_rejects_non_positive_page_margin(self):
        with tempfile.TemporaryDirectory() as tmp_name:
            tmp = Path(tmp_name)
            source = tmp / "report.md"
            source.write_text("# Test\n", encoding="utf-8")
            config_data = yaml.safe_load((ROOT / "gost.yaml").read_text(encoding="utf-8"))
            config_data["page"]["margin_left_cm"] = 0
            config = tmp / "invalid.yaml"
            config.write_text(
                yaml.safe_dump(config_data, allow_unicode=True, sort_keys=False),
                encoding="utf-8",
            )

            result = subprocess.run(
                [
                    sys.executable,
                    str(ROOT / "build.py"),
                    str(source),
                    "--config",
                    str(config),
                ],
                capture_output=True,
                text=True,
            )

        self.assertNotEqual(0, result.returncode)
        self.assertIn("invalid configuration: page.margin_left_cm must be greater than zero", result.stderr)
        self.assertNotIn("Traceback", result.stderr)

    def test_rejects_invalid_header_slot(self):
        with tempfile.TemporaryDirectory() as tmp_name:
            tmp = Path(tmp_name)
            source = tmp / "report.md"
            source.write_text("# Test\n", encoding="utf-8")
            config_data = yaml.safe_load((ROOT / "gost.yaml").read_text(encoding="utf-8"))
            config_data["header"]["left"] = "build_date"
            config = tmp / "invalid.yaml"
            config.write_text(
                yaml.safe_dump(config_data, allow_unicode=True, sort_keys=False),
                encoding="utf-8",
            )

            result = subprocess.run(
                [
                    sys.executable,
                    str(ROOT / "build.py"),
                    str(source),
                    "--config",
                    str(config),
                ],
                capture_output=True,
                text=True,
            )

        self.assertNotEqual(0, result.returncode)
        self.assertIn("invalid configuration: header.left must be a header slot", result.stderr)
        self.assertNotIn("Traceback", result.stderr)

    def test_helper_scripts_reject_invalid_configuration(self):
        with tempfile.TemporaryDirectory() as tmp_name:
            tmp = Path(tmp_name)
            config = tmp / "invalid.yaml"
            config.write_text("[]\n", encoding="utf-8")
            commands = (
                [
                    sys.executable,
                    str(ROOT / "scripts" / "make_reference.py"),
                    str(config),
                    str(tmp / "reference.docx"),
                ],
                [
                    sys.executable,
                    str(ROOT / "scripts" / "postprocess_docx.py"),
                    str(tmp / "document.docx"),
                    str(config),
                ],
            )
            for command in commands:
                with self.subTest(command=command[1]):
                    result = subprocess.run(command, capture_output=True, text=True)
                    self.assertNotEqual(0, result.returncode)
                    self.assertIn(
                        "invalid configuration: root must be a mapping",
                        result.stderr,
                    )
                    self.assertNotIn("Traceback", result.stderr)


if __name__ == "__main__":
    unittest.main()
