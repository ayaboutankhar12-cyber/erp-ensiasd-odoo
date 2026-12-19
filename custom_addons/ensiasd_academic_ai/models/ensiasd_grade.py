# -*- coding: utf-8 -*-
from odoo import api, fields, models, _
from odoo.exceptions import ValidationError

CONTROL_WEIGHT = 0.40
EXAM_WEIGHT = 0.60
VALIDATION_THRESHOLD = 12.0


def compute_final_grade(control_score: float, exam_score: float) -> float:
    """Calcule la note finale selon la pondération officielle : CC 40 % + Examen 60 %."""
    return round(float(control_score) * CONTROL_WEIGHT + float(exam_score) * EXAM_WEIGHT, 2)


def determine_result_state(final_score: float, threshold: float = VALIDATION_THRESHOLD) -> str:
    """Retourne 'validated' si la note finale est >= 12/20, sinon 'failed'."""
    return 'validated' if float(final_score) >= threshold else 'failed'


class EnsiasdGrade(models.Model):
    _name = 'ensiasd.grade'
    _description = "Note d'étudiant ENSIASD (CC 40 % + Examen 60 %, seuil 12/20)"
    _inherit = ['mail.thread', 'mail.activity.mixin']
    _order = 'grade_code'

    grade_code = fields.Char(string="ID note", required=True)
    student_id = fields.Many2one('ensiasd.student', string="Étudiant", required=True, ondelete='cascade', tracking=True)
    filiere_id = fields.Many2one(
        'ensiasd.filiere',
        related='student_id.filiere_id',
        string="Filière",
        store=True,
        readonly=True,
    )
    module_id = fields.Many2one('ensiasd.module', string="Module", required=True, ondelete='cascade', tracking=True)
    official_code = fields.Char(related='module_id.official_code', string="Code module", store=True)

    control_score = fields.Float(string="Note contrôle /20", digits=(5, 2), required=True, default=0.0, tracking=True)
    exam_score = fields.Float(string="Note examen /20", digits=(5, 2), required=True, default=0.0, tracking=True)
    final_score = fields.Float(
        string="Note finale /20",
        digits=(5, 2),
        compute='_compute_final_grade',
        store=True,
    )
    result_state = fields.Selection(
        [
            ('validated', "Validé (>= 12/20)"),
            ('failed', "Non validé / Rattrapage (< 12/20)"),
        ],
        string="Résultat",
        compute='_compute_final_grade',
        store=True,
        tracking=True,
    )
    data_status = fields.Selection(
        [
            ('simulated', "SIMULÉE (démonstration)"),
            ('official', "Officielle"),
        ],
        string="Statut des données",
        required=True,
        default='simulated',
    )
    source_note = fields.Char(
        string="Source des données",
        default="SIMULÉE (démonstration - aucun relevé officiel fourni)",
    )

    _grade_code_uniq = models.Constraint(
        'unique (grade_code)',
        "L'identifiant de note doit être unique.",
    )
    _student_module_uniq = models.Constraint(
        'unique (student_id, module_id)',
        "Un étudiant ne peut avoir qu'une seule ligne de note par module.",
    )

    @api.depends('control_score', 'exam_score')
    def _compute_final_grade(self):
        for rec in self:
            final_val = compute_final_grade(rec.control_score, rec.exam_score)
            rec.final_score = final_val
            rec.result_state = determine_result_state(final_val)

    @api.constrains('control_score', 'exam_score', 'student_id', 'module_id')
    def _check_grade_rules(self):
        for rec in self:
            if not (0.0 <= rec.control_score <= 20.0) or not (0.0 <= rec.exam_score <= 20.0):
                raise ValidationError(_("Les notes de contrôle et d'examen doivent être comprises entre 0 et 20."))
            if rec.student_id and rec.module_id and rec.student_id.filiere_id != rec.module_id.filiere_id:
                raise ValidationError(
                    _("Impossible d'attribuer une note du module '%(mod)s' (%(mf)s) à l'étudiant '%(stu)s' inscrit en %(sf)s.")
                    % {
                        'mod': rec.module_id.name,
                        'mf': rec.module_id.filiere_id.code,
                        'stu': rec.student_id.name,
                        'sf': rec.student_id.filiere_id.code,
                    }
                )

    @api.depends('grade_code', 'student_id.name', 'official_code', 'final_score')
    def _compute_display_name(self):
        for rec in self:
            rec.display_name = f"[{rec.grade_code}] {rec.student_id.name or ''} - {rec.official_code or ''} ({rec.final_score:.2f}/20)"
