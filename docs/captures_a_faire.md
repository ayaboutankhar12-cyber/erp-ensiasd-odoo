# Captures d'écran à réaliser (docs/screenshots/)

Déposez les images PNG avec **exactement** ces noms, puis lancez `python scripts/build_report.py`.

| Fichier | Où la prendre dans Odoo / terminal |
|---|---|
| 01_modules_installes.png | Applications > filtre « Installées » (Contacts, Employés, Calendrier, eLearning, ENSIASD) |
| 02_contact_etudiant.png | Fiche d'un étudiant (ENSIASD > Étudiants) avec le champ « Contact Odoo » |
| 03_employe_professeur.png | Fiche d'un professeur avec le champ « Fiche Employé Odoo » |
| 04_menu_ensiasd.png | Menu principal ENSIASD Scolarité & IA déplié |
| 05_liste_etudiants.png | Liste des étudiants importés (32 lignes) |
| 06_notes_validation.png | Fiche d'une note : note finale et résultat calculés (ex. CC 14 / Exam 11 -> 12,20 Validé) |
| 07_calendrier_evaluations.png | Calendrier Odoo avec les contrôles et examens |
| 08_support_cours_depot.png | Support de cours avec fichier joint et bouton « Générer le résumé IA » |
| 09_resume_ia_genere.png | Onglet « Résumé généré par IA » rempli, état « Résumé généré » |
| 10_vue_etudiant_resume.png | Même résumé vu depuis un compte étudiant (pas de bouton Générer) |
| 11_droits_etudiant_refus.png | Compte étudiant : seulement ses propres notes / pas d'accès aux autres menus |
| 12_import_log.png | Terminal après `python scripts/etl/import_to_odoo.py` (récapitulatif) |

Les captures **06 à 11** correspondent aux scénarios de recette T05 à T12 : après les avoir passés,
mettez « Réussi » (ou « Échec ») dans `docs/report_config.json` > `recette_resultats`.
