# -*- coding: utf-8 -*-
from odoo import api, fields, models


class EnsiasdFiliere(models.Model):
    _name = 'ensiasd.filiere'
    _description = "Filière académique ENSIASD"
    _inherit = ['mail.thread', 'mail.activity.mixin']
    _order = 'code'

    code = fields.Char(string="Code filière", required=True, tracking=True)
    name = fields.Char(string="Nom de la filière", required=True, tracking=True)
    academic_year = fields.Char(string="Année universitaire", required=True, default='2026-2027')
    semester = fields.Char(string="Semestre", required=True, default='S3')
    session = fields.Char(string="Session", required=True, default='Automne')
    active = fields.Boolean(default=True)

    student_ids = fields.One2many('ensiasd.student', 'filiere_id', string="Étudiants")
    module_ids = fields.One2many('ensiasd.module', 'filiere_id', string="Modules")

    student_count = fields.Integer(string="Nombre d'étudiants", compute='_compute_counts')
    module_count = fields.Integer(string="Nombre de modules", compute='_compute_counts')

    _code_uniq = models.Constraint(
        'unique (code)',
        "Le code de la filière doit être unique.",
    )

    @api.depends('student_ids', 'module_ids')
    def _compute_counts(self):
        for rec in self:
            rec.student_count = len(rec.student_ids)
            rec.module_count = len(rec.module_ids)

    @api.depends('code', 'name')
    def _compute_display_name(self):
        for rec in self:
            rec.display_name = f"[{rec.code}] {rec.name}" if rec.code else rec.name
