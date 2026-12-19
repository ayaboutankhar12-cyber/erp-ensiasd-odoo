# Projet ERP - Système de gestion de l'ENSIASD Taroudant (Odoo 20.0)

Remplacement de 7 fichiers Excel de scolarité par **Odoo 20.0 Community** : migration des données (ETL), module personnalisé
`ensiasd_academic_ai` et **résumé de cours par IA** intégré à Odoo.

## Contenu

| Dossier | Contenu |
|---|---|
| `custom_addons/ensiasd_academic_ai/` | Module Odoo (8 modèles, vues, droits, service IA dans `models/ai_utils.py`) |
| `data/raw_excel/` `data/cleaned/` | 7 fichiers Excel bruts (avec bruit) et nettoyés |
| `data/quality_reports/` | Rapport qualité du nettoyage + journal de la simulation d'import |
| `scripts/` | `generate_data.py`, `clean_data.py`, `validate_data.py`, `evaluate_summaries.py`, `build_report.py` |
| `scripts/etl/import_to_odoo.py` | Import XML-RPC idempotent avec journal (créé / mis à jour / rejeté) |
| `scripts/tests/` | Tests unitaires (`test_ai_utils_offline.py` : partout; `test_ensiasd_module.py` : poste avec Odoo) |
| `tests/sample_courses/` | 5 supports de cours de test (TXT, MD, PDF, DOCX, PDF scanné) + notions clés attendues |
| `docs/` | Rapport PDF, schémas, évaluation IA, liste des captures à faire, configuration du rapport |

## Démarrage rapide (Windows)

1. Installer les dépendances des scripts : `pip install -r requirements-etl.txt` (ou lancer `run_all.bat`).
2. Copier `.env.example` en `.env` et renseigner `ODOO_PASSWORD` (et une clé IA si besoin). **Ne jamais commiter `.env`.**
3. **Installer le module dans Odoo**
   - ajouter `custom_addons` à `addons_path` dans `odoo.conf`, redémarrer le service `odoo-server-20.0`;
   - installer les dépendances dans le Python d'Odoo : `"C:\Program Files\Odoo 20.0.20261005\python\python.exe" -m pip install requests pypdf`;
   - Applications > Mettre à jour la liste des applications > installer **ENSIASD Gestion Académique & Résumé IA**.
4. **Importer les données** : `python scripts/etl/import_to_odoo.py --create-users --default-password "MotDePasse@2026"`
   (simulation préalable : `--dry-run`). Relançable sans créer de doublons. Journal : `data/quality_reports/import_log.csv`.
5. **Configurer l'IA** : Paramètres > Technique > Paramètres système : `ensiasd_ai.provider` (gemini / groq / openai / ollama),
   `ensiasd_ai.api_key` (ou variable d'environnement du serveur `GEMINI_API_KEY`...). Ollama local : aucune clé.
6. **Tester** : ENSIASD > Supports de cours > Nouveau > joindre `tests/sample_courses/M234_intro_ERP.txt` > *Générer le résumé IA*.
7. **Évaluer l'IA** : `python scripts/evaluate_summaries.py --provider gemini` puis remplir `docs/evaluation/grille_notation_manuelle.xlsx`.
8. **Rapport** : prendre les captures listées dans `docs/captures_a_faire.md`, renseigner `docs/report_config.json`
   (noms, lien GitHub, résultats de recette), puis `python scripts/build_report.py` -> `docs/rapport/Rapport_ERP_ENSIASD.pdf` (max 25 pages, contrôlé automatiquement).

## Ce qui a été vérifié et ce qui reste à faire par l'équipe

Vérifié hors Odoo : 9 tests unitaires du service IA, import simulé complet (416 lignes, 0 rejet), évaluation de référence sans IA,
génération du rapport (16 pages), compilation de tous les fichiers Python et validité des XML.

**Non vérifié (aucun serveur Odoo disponible lors de la préparation)** : installation du module dans votre Odoo 20, import réel,
appels réels aux API IA, captures d'écran. Si l'installation signale une erreur, envoyez le message du journal Odoo pour correction.
