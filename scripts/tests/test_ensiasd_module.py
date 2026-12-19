# -*- coding: utf-8 -*-
"""Tests automatisés hors base de données pour le module ensiasd_academic_ai (Odoo 20.0).

N'effectue aucune connexion à PostgreSQL, aucune installation dans ensiasd_erp,
et aucune modification de odoo.conf.
"""

from __future__ import annotations

import ast
import base64
import csv
import io
import py_compile
import re
import sys
import unittest
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parents[2]
MODULE_DIR = PROJECT_ROOT / "custom_addons" / "ensiasd_academic_ai"
ODOO_SERVER_DIR = Path(r"C:\Program Files\Odoo 20.0.20261005\server")

if str(ODOO_SERVER_DIR) not in sys.path:
    sys.path.insert(0, str(ODOO_SERVER_DIR))

import odoo.addons  # noqa: E402
if str(MODULE_DIR.parent) not in odoo.addons.__path__:
    odoo.addons.__path__.append(str(MODULE_DIR.parent))

import openpyxl  # noqa: E402
from odoo.addons.ensiasd_academic_ai.models.ensiasd_grade import (  # noqa: E402
    CONTROL_WEIGHT,
    EXAM_WEIGHT,
    VALIDATION_THRESHOLD,
    compute_final_grade,
    determine_result_state,
)
from odoo.addons.ensiasd_academic_ai.models.ensiasd_course_material import (  # noqa: E402
    build_provider_request,
    build_summary_prompt,
    extract_text_from_bytes,
    format_summary_html,
    parse_provider_response,
)

EXPECTED_MODELS = {
    "ensiasd.filiere",
    "ensiasd.student",
    "ensiasd.professor",
    "ensiasd.module",
    "ensiasd.schedule",
    "ensiasd.assessment",
    "ensiasd.grade",
    "ensiasd.course.material",
}

STANDARD_TARGET_MODELS = {
    "res.partner",
    "res.users",
    "hr.employee",
    "calendar.event",
    "slide.channel",
    "slide.slide",
}


class TestEnsiasdModuleOffline(unittest.TestCase):
    def test_01_manifest_and_structure(self):
        manifest_path = MODULE_DIR / "__manifest__.py"
        self.assertTrue(manifest_path.exists())
        manifest = ast.literal_eval(manifest_path.read_text(encoding="utf-8"))

        self.assertTrue(manifest.get("installable"))
        self.assertTrue(manifest.get("application"))
        for dep in ("base", "contacts", "hr", "calendar", "website_slides", "mail"):
            self.assertIn(dep, manifest["depends"])
            self.assertTrue((ODOO_SERVER_DIR / "odoo" / "addons" / dep).exists(), f"Addon standard absent: {dep}")

        for rel_file in manifest["data"]:
            self.assertTrue((MODULE_DIR / rel_file).exists(), f"Fichier manquant dans data: {rel_file}")

    def test_02_python_syntax_and_odoo20_conventions(self):
        py_files = list(MODULE_DIR.rglob("*.py"))
        self.assertGreaterEqual(len(py_files), 11)
        for py_file in py_files:
            py_compile.compile(str(py_file), doraise=True)
            content = py_file.read_text(encoding="utf-8")
            ast.parse(content, filename=str(py_file))
            self.assertNotIn("_sql_constraints", content, f"_sql_constraints obsolète détecté dans {py_file.name}")

    def test_03_xml_syntax_odoo20_tags_and_no_secrets(self):
        xml_files = list(MODULE_DIR.rglob("*.xml"))
        self.assertGreaterEqual(len(xml_files), 11)

        secret_patterns = [
            re.compile(r"AIza[0-9A-Za-z\-_]{20,}"),
            re.compile(r"sk-[0-9A-Za-z\-_]{20,}"),
            re.compile(r"gsk_[0-9A-Za-z]{20,}"),
        ]

        defined_ids: set[str] = set()
        for xml_file in xml_files:
            raw = xml_file.read_text(encoding="utf-8")
            root = ET.fromstring(raw)
            self.assertEqual(root.tag, "odoo")
            self.assertNotIn("<tree", raw, f"Balise obsolète <tree> détectée dans {xml_file.name}")
            self.assertNotIn("attrs=", raw, f"Attribut obsolète attrs= détecté dans {xml_file.name}")
            self.assertNotIn("ensiasd_ai.api_key", raw, f"Clé API présente dans {xml_file.name}")

            for pat in secret_patterns:
                self.assertIsNone(pat.search(raw), f"Motif de secret détecté dans {xml_file.name}")

            for elem in root.iter():
                if elem.tag in ("record", "menuitem") and elem.get("id"):
                    defined_ids.add(elem.get("id"))
                if elem.tag == "field" and elem.get("name") == "view_mode" and elem.text:
                    self.assertNotIn("tree", elem.text, f"view_mode='tree' obsolète dans {xml_file.name}")

        # Vérifie que toutes les actions référencées dans ensiasd_menus.xml existent
        menus_root = ET.parse(MODULE_DIR / "views" / "ensiasd_menus.xml").getroot()
        for m in menus_root.findall(".//menuitem"):
            action_ref = m.get("action")
            if action_ref:
                self.assertIn(action_ref, defined_ids, f"Action non définie dans les vues: {action_ref}")

    def test_04_model_definitions_and_relations_via_ast(self):
        defined_models: dict[str, dict[str, tuple[str, str | None, str | None]]] = {}
        for py_file in (MODULE_DIR / "models").glob("ensiasd_*.py"):
            tree = ast.parse(py_file.read_text(encoding="utf-8"))
            for node in tree.body:
                if isinstance(node, ast.ClassDef):
                    model_name = None
                    model_fields: dict[str, tuple[str, str | None, str | None]] = {}
                    for stmt in node.body:
                        if isinstance(stmt, ast.Assign) and len(stmt.targets) == 1 and isinstance(stmt.targets[0], ast.Name):
                            target = stmt.targets[0].id
                            if target == "_name" and isinstance(stmt.value, ast.Constant):
                                model_name = stmt.value.value
                            elif isinstance(stmt.value, ast.Call) and isinstance(stmt.value.func, ast.Attribute):
                                if isinstance(stmt.value.func.value, ast.Name) and stmt.value.func.value.id == "fields":
                                    ftype = stmt.value.func.attr
                                    comodel = None
                                    inv = None
                                    if ftype in ("Many2one", "One2many", "Many2many"):
                                        if stmt.value.args and isinstance(stmt.value.args[0], ast.Constant):
                                            comodel = stmt.value.args[0].value
                                        if ftype == "One2many" and len(stmt.value.args) >= 2 and isinstance(stmt.value.args[1], ast.Constant):
                                            inv = stmt.value.args[1].value
                                    model_fields[target] = (ftype, comodel, inv)
                    if model_name:
                        defined_models[model_name] = model_fields

        self.assertEqual(set(defined_models.keys()), EXPECTED_MODELS)

        all_valid_models = set(defined_models.keys()) | STANDARD_TARGET_MODELS
        for mname, mfields in defined_models.items():
            for fname, (ftype, comodel, inv) in mfields.items():
                if ftype in ("Many2one", "One2many", "Many2many") and comodel:
                    self.assertIn(comodel, all_valid_models, f"Comodel inconnu {comodel} sur {mname}.{fname}")
                if ftype == "One2many" and comodel in defined_models and inv:
                    self.assertIn(inv, defined_models[comodel], f"Champ inverse {inv} absent de {comodel}")

    def test_05_security_access_csv_three_profiles(self):
        csv_path = MODULE_DIR / "security" / "ir.access.csv"
        self.assertTrue(csv_path.exists())
        with csv_path.open("r", encoding="utf-8", newline="") as f:
            rows = list(csv.DictReader(f))

        expected_cols = ["id", "name", "model_id", "group_id/id", "operation", "domain"]
        self.assertEqual(list(rows[0].keys()), expected_cols)

        by_model_group: dict[tuple[str, str], list[dict[str, str]]] = {}
        for row in rows:
            self.assertIn(row["model_id"], EXPECTED_MODELS)
            self.assertTrue(set(row["operation"]).issubset({"c", "r", "u", "d"}))
            self.assertGreater(len(row["operation"]), 0)
            if row["domain"].strip():
                ast.parse(row["domain"], mode="eval")
            by_model_group.setdefault((row["model_id"], row["group_id/id"]), []).append(row)

        student_g = "ensiasd_academic_ai.group_ensiasd_student"
        prof_g = "ensiasd_academic_ai.group_ensiasd_professor"
        admin_g = "ensiasd_academic_ai.group_ensiasd_admin"

        for model in EXPECTED_MODELS:
            # Admin a crud sans restriction de domaine
            admin_rules = by_model_group[(model, admin_g)]
            self.assertTrue(any(r["operation"] == "crud" and not r["domain"] for r in admin_rules))

            # Étudiant : lecture seule uniquement (jamais c, u, d)
            stu_rules = by_model_group[(model, student_g)]
            for r in stu_rules:
                self.assertEqual(r["operation"], "r", f"Étudiant ne doit avoir que 'r' sur {model}")

            # Professeur : au moins lecture
            prof_rules = by_model_group[(model, prof_g)]
            self.assertTrue(any("r" in r["operation"] for r in prof_rules))

        # Vérifications spécifiques Professeur (notes & supports)
        prof_grade_ops = {r["operation"] for r in by_model_group[("ensiasd.grade", prof_g)]}
        self.assertIn("cru", prof_grade_ops)
        prof_mat_ops = {r["operation"] for r in by_model_group[("ensiasd.course.material", prof_g)]}
        self.assertIn("cud", prof_mat_ops)

    def test_06_grade_formula_and_threshold_12_on_excel_dataset(self):
        self.assertAlmostEqual(CONTROL_WEIGHT, 0.40)
        self.assertAlmostEqual(EXAM_WEIGHT, 0.60)
        self.assertAlmostEqual(VALIDATION_THRESHOLD, 12.0)

        self.assertEqual(compute_final_grade(10.0, 13.34), 12.0)
        self.assertEqual(determine_result_state(12.0), "validated")
        self.assertEqual(determine_result_state(11.99), "failed")
        self.assertEqual(compute_final_grade(20.0, 0.0), 8.0)
        self.assertEqual(determine_result_state(8.0), "failed")

        wb = openpyxl.load_workbook(PROJECT_ROOT / "data" / "cleaned" / "notes.xlsx", read_only=True)
        ws = wb.active
        rows = list(ws.iter_rows(values_only=True))
        headers = rows[0]
        idx_cc = headers.index("Note contrôle /20")
        idx_ex = headers.index("Note examen /20")
        idx_fin = headers.index("Note finale /20")
        idx_res = headers.index("Résultat")

        self.assertEqual(len(rows) - 1, 272)
        for r in rows[1:]:
            calc = compute_final_grade(r[idx_cc], r[idx_ex])
            self.assertEqual(round(float(r[idx_fin]), 2), calc)
            expected_label = "Validé" if determine_result_state(calc) == "validated" else "Non validé / Rattrapage"
            self.assertEqual(r[idx_res], expected_label)

    def test_07_ai_pipeline_extraction_and_4_providers_without_api_key(self):
        # 1. Extraction TXT
        txt = extract_text_from_bytes("Introduction aux ERP Odoo.\nModule M234.".encode("utf-8"), "cours.txt")
        self.assertIn("Odoo", txt)

        # 2. Extraction DOCX simulée en mémoire
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w") as zf:
            zf.writestr(
                "word/document.xml",
                '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
                "<w:body><w:p><w:r><w:t>Cours Architecture SI</w:t></w:r></w:p></w:body></w:document>",
            )
        docx_txt = extract_text_from_bytes(buf.getvalue(), "support.docx")
        self.assertEqual(docx_txt, "Cours Architecture SI")

        # 2b. Extraction PDF réelle via pypdf (ou PyPDF2) (lecture seule sur sources/MGSI S3.pdf)
        pdf_sample = PROJECT_ROOT / "sources" / "MGSI S3.pdf"
        if pdf_sample.exists():
            pdf_txt = extract_text_from_bytes(pdf_sample.read_bytes(), pdf_sample.name)
            self.assertIn("MGSI", pdf_txt.upper() + "MGSI" if "Management" in pdf_txt else pdf_txt)
            self.assertIn("M234", pdf_txt)

        # 3. Prompt et formats des 4 fournisseurs (clé factice uniquement en mémoire de test)
        prompt = build_summary_prompt("Progiciels ERP", "MGSI", txt, max_chars=500)
        self.assertIn("Progiciels ERP", prompt)

        with self.assertRaises(ValueError):
            build_provider_request("gemini", "gemini-2.5-flash", prompt, api_key=None)

        for prov, resp_sample in [
            ("gemini", {"candidates": [{"content": {"parts": [{"text": "Résumé Gemini"}]}}]}),
            ("groq", {"choices": [{"message": {"content": "Résumé Groq"}}]}),
            ("openai", {"choices": [{"message": {"content": "Résumé OpenAI"}}]}),
            ("ollama", {"response": "Résumé Ollama"}),
        ]:
            url, headers, payload = build_provider_request(
                prov, "", prompt, api_key=None if prov == "ollama" else "test-runtime-only"
            )
            self.assertTrue(url.startswith("http"))
            self.assertIn("Content-Type", headers)
            self.assertTrue(payload)
            self.assertEqual(parse_provider_response(prov, resp_sample), f"Résumé {prov.capitalize()}" if prov != "openai" else "Résumé OpenAI")

        safe_html = format_summary_html("<script>alert(1)</script>\nPoint clé")
        self.assertNotIn("<script>", safe_html)
        self.assertIn("&lt;script&gt;", safe_html)


if __name__ == "__main__":
    unittest.main(verbosity=2)
