# -*- coding: utf-8 -*-
from odoo import api, fields, models


class EnsiasdStudent(models.Model):
    _name = 'ensiasd.student'
    _description = "Étudiant ENSIASD"
    _inherit = ['mail.thread', 'mail.activity.mixin']
    _order = 'student_code'

    student_code = fields.Char(string="ID étudiant", required=True, tracking=True)
    name = fields.Char(string="Nom complet", required=True, tracking=True)
    last_name = fields.Char(string="Nom", required=True)
    first_name = fields.Char(string="Prénom", required=True)

    partner_id = fields.Many2one(
        'res.partner',
        string="Contact Odoo",
        required=True,
        ondelete='restrict',
        help="Fiche contact standard dans le module Contacts.",
    )
    user_id = fields.Many2one(
        'res.users',
        string="Compte utilisateur",
        ondelete='set null',
        help="Compte utilisé pour l'accès étudiant aux notes et résumés IA.",
    )
    email = fields.Char(related='partner_id.email', string="Email", readonly=False, store=True)
    phone = fields.Char(related='partner_id.phone', string="Téléphone", readonly=False, store=True)

    filiere_id = fields.Many2one('ensiasd.filiere', string="Filière", required=True, tracking=True)
    filiere_code = fields.Char(related='filiere_id.code', string="Code filière", store=True)
    academic_year = fields.Char(string="Année universitaire", required=True, default='2026-2027')
    semester = fields.Char(string="Semestre", required=True, default='S3')
    assignment_status = fields.Selection(
        [
            ('confirmed_official', "Confirmée (officielle - convocation)"),
            ('confirmed_mandatory', "Confirmée (obligatoire)"),
            ('simulated', "Simulée (non officielle)"),
        ],
        string="Statut d'affectation",
        required=True,
        default='simulated',
        tracking=True,
    )
    cne = fields.Char(string="CNE", help="Code National de l'Étudiant si disponible dans les sources.")
    active = fields.Boolean(default=True)

    note_ids = fields.One2many('ensiasd.grade', 'student_id', string="Notes")
    average_score = fields.Float(string="Moyenne générale /20", compute='_compute_average_score', digits=(5, 2))
    validated_count = fields.Integer(string="Modules validés", compute='_compute_average_score')

    _student_code_uniq = models.Constraint(
        'unique (student_code)',
        "L'identifiant étudiant doit être unique.",
    )

    @api.depends('note_ids.final_score', 'note_ids.result_state')
    def _compute_average_score(self):
        for rec in self:
            notes = rec.note_ids
            if notes:
                rec.average_score = round(sum(notes.mapped('final_score')) / len(notes), 2)
                rec.validated_count = len(notes.filtered(lambda n: n.result_state == 'validated'))
            else:
                rec.average_score = 0.0
                rec.validated_count = 0

    @api.depends('student_code', 'name')
    def _compute_display_name(self):
        for rec in self:
            rec.display_name = f"[{rec.student_code}] {rec.name}" if rec.student_code else rec.name
