# -*- coding: utf-8 -*-
"""Tests exécutables partout (sans Odoo, sans internet) : python -m unittest scripts/tests/test_ai_utils_offline.py -v"""
import importlib.util
import io
import unittest
import zipfile
from pathlib import Path
from unittest import mock

ROOT = Path(__file__).resolve().parents[2]
spec = importlib.util.spec_from_file_location("ai_utils", ROOT / "custom_addons/ensiasd_academic_ai/models/ai_utils.py")
ai = importlib.util.module_from_spec(spec)
spec.loader.exec_module(ai)
SAMPLES = ROOT / "tests" / "sample_courses"


class TestExtraction(unittest.TestCase):
    def test_txt_md(self):
        for f in ("M234_intro_ERP.txt", "M232_scrum.md"):
            self.assertGreater(len(ai.extract_text_from_bytes((SAMPLES / f).read_bytes(), f)), 1000)

    def test_pdf_docx(self):
        self.assertIn("ACID", ai.extract_text_from_bytes((SAMPLES / "M233_bases_de_donnees.pdf").read_bytes(), "x.pdf"))
        self.assertIn("transformation", ai.extract_text_from_bytes((SAMPLES / "M237_1_transformation_digitale.docx").read_bytes(), "x.docx").lower())

    def test_scanned_pdf_rejected_clearly(self):
        with self.assertRaises(ValueError) as ctx:
            ai.extract_text_from_bytes((SAMPLES / "M237_python_scanne.pdf").read_bytes(), "scan.pdf")
        self.assertIn("scanné", str(ctx.exception))

    def test_unsupported_and_empty(self):
        with self.assertRaises(ValueError):
            ai.extract_text_from_bytes(b"abc", "image.png")
        with self.assertRaises(ValueError):
            ai.extract_text_from_bytes(b"", "a.txt")


class TestPromptAndProviders(unittest.TestCase):
    def test_prompt_truncation_flag(self):
        p = ai.build_summary_prompt("ERP", "MGSI", "x" * 100, max_chars=10)
        self.assertIn("tronqué", p)

    def test_all_providers_roundtrip(self):
        samples = {"gemini": {"candidates": [{"content": {"parts": [{"text": "ok"}]}}]},
                   "groq": {"choices": [{"message": {"content": "ok"}}]},
                   "openai": {"choices": [{"message": {"content": "ok"}}]},
                   "ollama": {"response": "ok"}}
        for prov, resp in samples.items():
            url, headers, payload = ai.build_provider_request(prov, "", "p", api_key=None if prov == "ollama" else "k")
            self.assertTrue(url.startswith("http"))
            self.assertEqual(ai.parse_provider_response(prov, resp), "ok")

    def test_missing_key(self):
        with self.assertRaises(ValueError):
            ai.build_provider_request("groq", "", "p", api_key=None)

    def test_html_escaped(self):
        self.assertNotIn("<script>", ai.format_summary_html("<script>x</script>"))

    def test_retry_on_429_then_success(self):
        r429, ok = mock.Mock(status_code=429), mock.Mock(status_code=200)
        ok.raise_for_status.return_value = None
        ok.json.return_value = {"response": "résumé"}
        with mock.patch.object(ai.requests, "post", side_effect=[r429, ok]), mock.patch.object(ai.time, "sleep"):
            text, _ = ai.call_llm("ollama", "m", "p")
        self.assertEqual(text, "résumé")


if __name__ == "__main__":
    unittest.main(verbosity=2)
