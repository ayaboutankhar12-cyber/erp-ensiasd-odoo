# -*- coding: utf-8 -*-
from odoo import api, fields, models


class EnsiasdSchedule(models.Model):
    _name = 'ensiasd.schedule'
    _description = "Séance d'enseignement ENSIASD"
    _order = 'day_of_week, start_time, filiere_id, student_group'

    schedule_code = fields.Char(string="ID horaire", required=True)
    module_id = fields.Many2one('ensiasd.module', string="Module", required=True, ondelete='cascade')
    filiere_id = fields.Many2one(
        'ensiasd.filiere',
        related='module_id.filiere_id',
        string="Filière",
        store=True,
        readonly=True,
    )
    professor_id = fields.Many2one('ensiasd.professor', string="Professeur", required=True)
    day_of_week = fields.Selection(
        [
            ('Lundi', 'Lundi'),
            ('Mardi', 'Mardi'),
            ('Mercredi', 'Mercredi'),
            ('Jeudi', 'Jeudi'),
            ('Vendredi', 'Vendredi'),
        ],
        string="Jour",
        required=True,
    )
    start_time = fields.Char(string="Heure de début", required=True)
    end_time = fields.Char(string="Heure de fin", required=True)
    session_type = fields.Selection(
        [('CM', 'CM'), ('TD', 'TD'), ('TP', 'TP')],
        string="Type de séance",
        required=True,
    )
    student_group = fields.Selection(
        [('Tous', 'Tous'), ('G1', 'G1'), ('G2', 'G2')],
        string="Groupe",
        required=True,
        default='Tous',
    )
    room = fields.Char(string="Salle", required=True)
    academic_year = fields.Char(string="Année universitaire", required=True, default='2026-2027')
    semester = fields.Char(string="Semestre", required=True, default='S3')
    calendar_event_id = fields.Many2one(
        'calendar.event',
        string="Événement Calendrier Odoo",
        ondelete='set null',
    )
    has_conflict = fields.Boolean(
        string="Chevauchement signalé",
        compute='_compute_has_conflict',
        help="Signale si le professeur ou la salle est déjà occupé au même créneau.",
    )

    _schedule_code_uniq = models.Constraint(
        'unique (schedule_code)',
        "L'identifiant de séance horaire doit être unique.",
    )

    @api.depends('day_of_week', 'start_time', 'professor_id', 'room')
    def _compute_has_conflict(self):
        for rec in self:
            if not rec.id or not rec.day_of_week or not rec.start_time:
                rec.has_conflict = False
                continue
            domain = [
                ('id', '!=', rec.id),
                ('day_of_week', '=', rec.day_of_week),
                ('start_time', '=', rec.start_time),
                '|',
                ('professor_id', '=', rec.professor_id.id),
                ('room', '=', rec.room),
            ]
            rec.has_conflict = bool(self.search_count(domain))

    @api.depends('schedule_code', 'module_id.official_code', 'session_type', 'day_of_week', 'start_time')
    def _compute_display_name(self):
        for rec in self:
            mod_code = rec.module_id.official_code or ''
            rec.display_name = f"[{rec.schedule_code}] {mod_code} {rec.session_type} ({rec.day_of_week} {rec.start_time})"
