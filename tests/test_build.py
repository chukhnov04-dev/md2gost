"""Tests for build command diagnostics."""
import shutil
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]


class BuildCommandTest(unittest.TestCase):
    def test_doctor_reports_available_environment(self):
        result = subprocess.run(
            [sys.executable, str(ROOT / "build.py"), "--doctor"],
            capture_output=True,
            text=True,
        )

        self.assertEqual(0, result.returncode, result.stderr)
        self.assertIn("environment: OK", result.stdout)
        self.assertIn("pandoc:", result.stdout)
        self.assertIn("pdfinfo:", result.stdout)

    def test_timeout_stops_build_with_clear_message(self):
        with tempfile.TemporaryDirectory() as tmp_name:
            source = Path(tmp_name) / "report.md"
            source.write_text("# Test\n", encoding="utf-8")
            result = subprocess.run(
                [
                    sys.executable,
                    str(ROOT / "build.py"),
                    str(source),
                    "--timeout",
                    "0.001",
                ],
                capture_output=True,
                text=True,
            )

        self.assertNotEqual(0, result.returncode)
        self.assertIn("timed out after", result.stderr)
        self.assertNotIn("Traceback", result.stderr)

    def test_verbose_prints_external_commands(self):
        with tempfile.TemporaryDirectory() as tmp_name:
            source = Path(tmp_name) / "report.md"
            source.write_text("# Test\n", encoding="utf-8")
            result = subprocess.run(
                [sys.executable, str(ROOT / "build.py"), str(source), "--verbose"],
                capture_output=True,
                text=True,
            )

        self.assertEqual(0, result.returncode, result.stderr)
        self.assertIn("  $ ", result.stdout)

    def test_keep_temp_preserves_reference_template(self):
        with tempfile.TemporaryDirectory() as tmp_name:
            source = Path(tmp_name) / "report.md"
            source.write_text("# Test\n", encoding="utf-8")
            result = subprocess.run(
                [sys.executable, str(ROOT / "build.py"), str(source), "--keep-temp"],
                capture_output=True,
                text=True,
            )

        self.assertEqual(0, result.returncode, result.stderr)
        marker = "  temporary files: "
        temp_dir = Path(next(line[len(marker):] for line in result.stdout.splitlines()
                             if line.startswith(marker)))
        try:
            self.assertTrue((temp_dir / "reference.docx").is_file())
        finally:
            shutil.rmtree(temp_dir)


if __name__ == "__main__":
    unittest.main()
