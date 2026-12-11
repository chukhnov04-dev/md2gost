"""Tests for PDF semantic validation."""
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]


class PdfValidationTest(unittest.TestCase):
    def run_validator(self, pdf: Path) -> subprocess.CompletedProcess:
        return subprocess.run(
            [sys.executable, str(ROOT / "scripts" / "validate_pdf.py"), str(pdf)],
            capture_output=True,
            text=True,
        )

    def test_rejects_invalid_pdf(self):
        with tempfile.TemporaryDirectory() as tmp_name:
            pdf = Path(tmp_name) / "invalid.pdf"
            pdf.write_text("not a PDF", encoding="utf-8")
            result = self.run_validator(pdf)

        self.assertNotEqual(0, result.returncode)
        self.assertIn("PDF validation: ERROR: cannot read PDF", result.stderr)
        self.assertNotIn("Traceback", result.stderr)

    def test_build_reports_pdf_validation_success(self):
        with tempfile.TemporaryDirectory() as tmp_name:
            tmp = Path(tmp_name)
            source = tmp / "report.md"
            source.write_text("---\ntitle_page: false\n---\n\n# Test\n", encoding="utf-8")
            output = tmp / "out"
            result = subprocess.run(
                [
                    sys.executable,
                    str(ROOT / "build.py"),
                    str(source),
                    "--to",
                    "pdf",
                    "--outdir",
                    str(output),
                ],
                capture_output=True,
                text=True,
            )

        self.assertEqual(0, result.returncode, result.stderr)
        self.assertIn("PDF validation: OK", result.stdout)


if __name__ == "__main__":
    unittest.main()
