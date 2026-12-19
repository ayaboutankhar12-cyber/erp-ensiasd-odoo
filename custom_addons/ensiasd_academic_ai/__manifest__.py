# -*- coding: utf-8 -*-
{
    'name': 'ENSIASD Gestion Académique & Résumé IA',
    'version': '20.0.1.0.0',
    'category': 'Education',
    'sequence': 10,
    'summary': "Centralisation de la scolarité de l'ENSIASD Taroudant et résumé de cours par IA",
    'description': """
Module ERP académique conçu pour l'ENSIASD Taroudant (Odoo 20.0 Community) :
- Gestion des filières (MGSI, IL), étudiants (32), professeurs (12) et modules (17)
- Planification des horaires (CM/TD/TP, G1/G2/Tous), contrôles continus et examens
- Gestion des notes avec pondération CC 40 % + Examen 60 % et seuil de validation 12/20
- Service intelligent de résumé de supports de cours par IA (Gemini, Groq, OpenAI, Ollama)
- Intégration avec Contacts, Employés, Calendrier et eLearning
    """,
    'author': 'ENSIASD Taroudant - Équipe Intégration ERP',
    'license': 'LGPL-3',
    'depends': [
        'base',
        'contacts',
        'hr',
        'calendar',
        'website_slides',
        'mail',
    ],
    'data': [
        'security/ensiasd_security.xml',
        'security/ir.access.csv',
        'data/ir_config_parameter_data.xml',
        'views/ensiasd_filiere_views.xml',
        'views/ensiasd_student_views.xml',
        'views/ensiasd_professor_views.xml',
        'views/ensiasd_module_views.xml',
        'views/ensiasd_schedule_views.xml',
        'views/ensiasd_assessment_views.xml',
        'views/ensiasd_grade_views.xml',
        'views/ensiasd_course_material_views.xml',
        'views/ensiasd_menus.xml',
    ],
    'external_dependencies': {'python': ['requests']},
    'installable': True,
    'application': True,
    'auto_install': False,
}
