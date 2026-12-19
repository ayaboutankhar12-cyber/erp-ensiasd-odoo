@echo off
REM Exécution complète sous Windows (depuis la racine du projet)
python -m venv .venv
call .venv\Scripts\activate
pip install -r requirements-etl.txt
echo === 1. Tests hors Odoo ===
python -m unittest scripts/tests/test_ai_utils_offline.py -v
echo === 2. Simulation de l'import ===
python scripts\etl\import_to_odoo.py --dry-run
echo === 3. Import reel (renseignez .env avant) ===
REM python scripts\etl\import_to_odoo.py --create-users --default-password "ChangezMoi@2026"
echo === 4. Evaluation IA (baseline) ===
python scripts\evaluate_summaries.py --provider offline
REM python scripts\evaluate_summaries.py --provider gemini
echo === 5. Rapport PDF ===
python scripts\build_report.py
pause
