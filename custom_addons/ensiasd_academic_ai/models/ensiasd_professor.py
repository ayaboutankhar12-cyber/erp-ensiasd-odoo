# -*- coding: utf-8 -*-
from odoo import api, fields, models


class EnsiasdProfessor(models.Model):
    _name = 'ensiasd.professor'
    _description = "Professeur ENSIASD"
    _inherit = ['mail.thread', 'mail.activity.mixin']
    _order = 'prof_code'

    prof_code = fields.Char(string="ID professeur", required=True, tracking=True)
    name = fields.Char(string="Nom complet", required=True, tracking=True)
    last_name = fields.Char(string="Nom", required=True)
    first_name = fields.Char(string="Prénom", required=True)

    employee_id = fields.Many2one(
        'hr.employee',
        string="Fiche Employé Odoo",
        ondelete='restrict',
        help="Employé correspondant dans le module standard Employés (hr).",
    )
    partner_id = fields.Many2one(
        'res.partner',
        string="Contact Odoo",
        ondelete='restrict',
    )
    user_id = fields.Many2one(
        'res.users',
        string="Compte utilisateur",
        ondelete='set null',
    )

    email = fields.Char(string="Email fictif")
    phone = fields.Char(string="Téléphone fictif")
    filiere_ids = fields.Many2many('ensiasd.filiere', string="Filière(s)")
    module_ids = fields.One2many('ensiasd.module', 'professor_id', string="Modules enseignés")
    module_count = fields.Integer(string="Nombre de modules", compute='_compute_module_count')
    active = fields.Boolean(default=True)

    _prof_code_uniq = models.Constraint(
        'unique (prof_code)',
        "L'identifiant professeur doit être unique.",
    )

    @api.depends('module_ids')
    def _compute_module_count(self):
        for rec in self:
            rec.module_count = len(rec.module_ids)

    @api.depends('prof_code', 'name')
    def _compute_display_name(self):
        for rec in self:
            rec.display_name = f"[{rec.prof_code}] {rec.name}" if rec.prof_code else rec.name
