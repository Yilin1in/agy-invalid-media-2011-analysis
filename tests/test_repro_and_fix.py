#!/usr/bin/env python3
"""Unit tests for repro sample generation, DOCX inspection, CRC repair, and lossless PDF export."""

from __future__ import annotations

import os
import sys
import tempfile
import unittest
import zipfile

REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(REPO_ROOT, "scripts"))

import check_and_fix_docx as tool  # noqa: E402
import generate_repro_samples as gen  # noqa: E402


class TestReproAndFixToolkit(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp = tempfile.TemporaryDirectory()
        self.samples = gen.build_samples(self.tmp.name)

    def tearDown(self) -> None:
        self.tmp.cleanup()

    def test_minimal_text_sample_is_healthy(self) -> None:
        rep = tool.inspect_docx(self.samples["minimal_text"])
        self.assertTrue(rep.ok)
        self.assertEqual(rep.bad_crc_entries, [])
        self.assertGreater(rep.text_chars, 0)
        self.assertEqual(rep.image_count, 0)

    def test_zero_text_image_only_detected(self) -> None:
        path = self.samples["zero_text_image_only"]
        with zipfile.ZipFile(path) as z:
            self.assertIsNone(z.testzip())
        rep = tool.inspect_docx(path)
        self.assertFalse(rep.ok)
        self.assertEqual(rep.bad_crc_entries, [])
        self.assertTrue(rep.is_zero_text_image_only)
        self.assertEqual(rep.image_count, 1)

    def test_wps_bad_crc_detected_and_repaired_losslessly(self) -> None:
        path = self.samples["wps_bad_crc"]
        with zipfile.ZipFile(path) as z:
            self.assertEqual(z.testzip(), "word/media/image1.jpeg")

        before = tool.inspect_docx(path)
        self.assertEqual(len(before.bad_crc_entries), 1)
        self.assertEqual(before.bad_crc_entries[0][0], "word/media/image1.jpeg")
        self.assertEqual(before.bad_crc_entries[0][1], "00000000")

        fixed = tool.repair_docx_crc(path, keep_backup=True)
        self.assertEqual(len(fixed), 1)
        self.assertTrue(os.path.exists(path + ".orig"))

        with zipfile.ZipFile(path) as z:
            self.assertIsNone(z.testzip())
            self.assertEqual(z.read("word/media/image1.jpeg"), gen.MINIMAL_1X1_JPEG)

        after = tool.inspect_docx(path)
        self.assertEqual(after.bad_crc_entries, [])
        self.assertTrue(after.is_zero_text_image_only)

    def test_lossless_pdf_export_from_zero_text_docx(self) -> None:
        pdf_path = os.path.join(self.tmp.name, "exported.pdf")
        pages = tool.convert_jpeg_docx_to_pdf(self.samples["zero_text_image_only"], pdf_path)
        self.assertEqual(pages, 1)
        self.assertTrue(os.path.exists(pdf_path))
        status = tool.inspect_pdf(pdf_path)
        self.assertTrue(status.startswith("[OK"))
        with open(pdf_path, "rb") as f:
            raw = f.read()
        self.assertIn(gen.MINIMAL_1X1_JPEG, raw)


if __name__ == "__main__":
    unittest.main()
