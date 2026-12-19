# -*- coding: utf-8 -*-
from odoo import api, fields, models


class EnsiasdModule(models.Model):
    _name = 'ensiasd.module'
    _description = "Module académique ENSIASD"
    _inherit = ['mail.thread', 'mail.activity.mixin']
    _order = 'module_code_id'

    module_code_id = fields.Char(string="ID module", required=True, tracking=True)
    official_code = fields.Char(string="Code module officiel", required=True, tracking=True)
    name = fields.Char(string="Nom du module", required=True, tracking=True)

    filiere_id = fields.Many2one('ensiasd.filiere', string="Filière", required=True, tracking=True)
    filiere_code = fields.Char(related='filiere_id.code', string="Code filière", store=True)
    professor_id = fields.Many2one('ensiasd.professor', string="Professeur responsable", required=True, tracking=True)
    slide_channel_id = fields.Many2one(
        'slide.channel',
        string="Cours eLearning Odoo",
        ondelete='set null',
        help="Lien optionnel vers le module standard eLearning (website_slides).",
    )

    schedule_ids = fields.One2many('ensiasd.schedule', 'module_id', string="Séances horaires")
    assessment_ids = fields.One2many('ensiasd.assessment', 'module_id', string="Évaluations")
    material_ids = fields.One2many('ensiasd.course.material', 'module_id', string="Supports de cours & Résumés IA")
    material_count = fields.Integer(string="Nombre de supports", compute='_compute_material_count')
    active = fields.Boolean(default=True)

    _module_code_id_uniq = models.Constraint(
        'unique (module_code_id)',
        "L'identifiant unique du module (MODxxx) ne peut pas être dupliqué.",
    )
    _official_code_filiere_uniq = models.Constraint(
        'unique (official_code, filiere_id)',
        "Un même code module officiel ne peut exister qu'une seule fois par filière.",
    )

    @api.depends('material_ids')
    def _compute_material_count(self):
        for rec in self:
            rec.material_count = len(rec.material_ids)

    @api.depends('official_code', 'name', 'filiere_code')
    def _compute_display_name(self):
        for rec in self:
            prefix = f"[{rec.filiere_code} - {rec.official_code}]" if rec.filiere_code else rec.official_code
            rec.display_name = f"{prefix} {rec.name}" if prefix else rec.name
