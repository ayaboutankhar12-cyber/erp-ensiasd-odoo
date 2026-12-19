# -*- coding: utf-8 -*-
from odoo import api, fields, models


class EnsiasdAssessment(models.Model):
    _name = 'ensiasd.assessment'
    _description = "Contrôle continu ou Examen ENSIASD"
    _inherit = ['mail.thread', 'mail.activity.mixin']
    _order = 'date, start_time, filiere_id'

    assessment_code = fields.Char(string="ID évaluation", required=True, tracking=True)
    assessment_type = fields.Selection(
        [
            ('control', "Contrôle continu"),
            ('exam', "Examen final"),
        ],
        string="Type d'évaluation",
        required=True,
        tracking=True,
    )
    module_id = fields.Many2one('ensiasd.module', string="Module", required=True, ondelete='cascade')
    filiere_id = fields.Many2one(
        'ensiasd.filiere',
        related='module_id.filiere_id',
        string="Filière",
        store=True,
        readonly=True,
    )
    official_code = fields.Char(related='module_id.official_code', string="Code module", store=True)
    date = fields.Date(string="Date", required=True, tracking=True)
    start_time = fields.Char(string="Heure de début", required=True)
    end_time = fields.Char(string="Heure de fin", required=True)
    room = fields.Char(string="Salle(s)", required=True)
    responsible_professor_id = fields.Many2one(
        'ensiasd.professor',
        string="Professeur responsable",
        ondelete='set null',
    )
    supervisor_professor_id = fields.Many2one(
        'ensiasd.professor',
        string="Professeur surveillant",
        ondelete='set null',
    )
    data_status = fields.Selection(
        [
            ('official_individual', "Officielle (convocation individuelle)"),
            ('official_general', "Officielle (calendrier général)"),
            ('simulated', "SIMULÉE"),
        ],
        string="Statut des données",
        required=True,
        default='official_general',
        tracking=True,
    )
    source_note = fields.Char(string="Source des données", required=True)
    calendar_event_id = fields.Many2one(
        'calendar.event',
        string="Événement Calendrier Odoo",
        ondelete='set null',
    )

    _assessment_code_uniq = models.Constraint(
        'unique (assessment_code)',
        "L'identifiant de l'évaluation doit être unique.",
    )

    @api.depends('assessment_code', 'official_code', 'assessment_type', 'date')
    def _compute_display_name(self):
        for rec in self:
            label = "CC" if rec.assessment_type == 'control' else "Exam"
            rec.display_name = f"[{rec.assessment_code}] {label} {rec.official_code or ''} ({rec.date or ''})"
