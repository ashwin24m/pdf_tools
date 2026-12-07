import tempfile
import unittest
from pathlib import Path

import fitz

from convert import (
    _unique_headers,
    compress_pdf,
    protect_pdf,
    unprotect_pdf,
)


class ConversionTests(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.root = Path(self.temp_dir.name)
        self.source = self.root / "source.pdf"

        document = fitz.open()
        page = document.new_page()
        page.insert_text((72, 72), "PDF Tools regression test")
        document.save(self.source)
        document.close()

    def tearDown(self):
        self.temp_dir.cleanup()

    def test_duplicate_headers_are_made_unique(self):
        self.assertEqual(
            _unique_headers(["Name", "Name", None, "Name"]),
            ["Name", "Name_2", "Column 3", "Name_3"],
        )

    def test_compression_keeps_text_searchable(self):
        output = self.root / "optimized.pdf"
        compress_pdf(str(self.source), str(output))

        with fitz.open(output) as document:
            self.assertIn("PDF Tools regression test", document[0].get_text())

    def test_protect_then_unlock_round_trip(self):
        protected = self.root / "protected.pdf"
        unlocked = self.root / "unlocked.pdf"

        protect_pdf(str(self.source), str(protected), "test-password")
        with self.assertRaises(Exception):
            fitz.open(protected).load_page(0).get_text()

        unprotect_pdf(str(protected), str(unlocked), "test-password")
        with fitz.open(unlocked) as document:
            self.assertIn("PDF Tools regression test", document[0].get_text())

    def test_wrong_password_is_rejected(self):
        protected = self.root / "protected.pdf"
        protect_pdf(str(self.source), str(protected), "correct-password")

        with self.assertRaises(ValueError):
            unprotect_pdf(str(protected), str(self.root / "bad.pdf"), "wrong-password")


if __name__ == "__main__":
    unittest.main()
