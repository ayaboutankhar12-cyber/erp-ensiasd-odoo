# -*- coding: utf-8 -*-
import base64
import os
import time

from odoo import api, fields, models, _
from odoo.exceptions import UserError

from .ai_utils import (  # noqa: F401  (ré-exportés pour les tests existants)
    DEFAULT_MODELS,
    DEFAULT_OLLAMA_URL,
    ENV_KEY_MAP,
    build_provider_request,
    build_summary_prompt,
    call_llm,
    extract_text_from_bytes,
    format_summary_html,
    parse_provider_response,
)


class EnsiasdCourseMaterial(models.Model):
    _name = 'ensiasd.course.material'
    _description = "Support de cours et Résumé IA ENSIASD"
    _inherit = ['mail.thread', 'mail.activity.mixin']
    _order = 'create_date desc, id desc'

    name = fields.Char(string="Titre du support", required=True, tracking=True)
    module_id = fields.Many2one('ensiasd.module', string="Module", required=True, ondelete='cascade', tracking=True)
    filiere_id = fields.Many2one(
        'ensiasd.filiere',
        related='module_id.filiere_id',
        string="Filière",
        store=True,
        readonly=True,
    )
    professor_id = fields.Many2one(
        'ensiasd.professor',
        string="Professeur déposant",
        required=True,
        tracking=True,
    )
    slide_id = fields.Many2one(
        'slide.slide',
        string="Contenu eLearning Odoo",
        ondelete='set null',
        help="Lien optionnel vers une ressource du module eLearning.",
    )

    attachment_file = fields.Binary(string="Support de cours (PDF/DOCX/TXT)", required=True, attachment=True)
    attachment_filename = fields.Char(string="Nom du fichier")
    extracted_text = fields.Text(string="Texte extrait du support", readonly=True)

    ai_provider = fields.Selection(
        [
            ('gemini', 'Google Gemini (API)'),
            ('groq', 'Groq (API)'),
            ('openai', 'OpenAI (API)'),
            ('ollama', 'Ollama (Modèle local)'),
        ],
        string="Fournisseur IA",
        required=True,
        default='gemini',
        tracking=True,
    )
    ai_model = fields.Char(string="Modèle IA utilisé", help="Laissé vide pour utiliser le modèle configuré par défaut.")
    summary_method = fields.Text(
        string="Méthode de résumé",
        readonly=True,
        default="Extraction textuelle (pypdf / DOCX XML / UTF-8) puis synthèse structurée via LLM.",
    )
    summary_plain = fields.Text(string="Résumé IA (texte brut)", readonly=True)
    ai_summary = fields.Html(string="Résumé généré par IA", readonly=True)

    state = fields.Selection(
        [
            ('draft', "Brouillon (non résumé)"),
            ('generated', "Résumé généré"),
            ('error', "Erreur de génération"),
        ],
        string="Statut du résumé",
        default='draft',
        required=True,
        tracking=True,
    )
    is_published = fields.Boolean(string="Visible aux étudiants", default=True, tracking=True)
    generated_at = fields.Datetime(string="Date de génération", readonly=True)
    generation_duration = fields.Float(string="Durée d'exécution (s)", digits=(6, 2), readonly=True)
    error_message = fields.Text(string="Dernière erreur", readonly=True)

    @api.onchange('module_id')
    def _onchange_module_id(self):
        if self.module_id and self.module_id.professor_id:
            self.professor_id = self.module_id.professor_id

    @api.onchange('ai_provider')
    def _onchange_ai_provider(self):
        if self.ai_provider:
            self.ai_model = DEFAULT_MODELS.get(self.ai_provider, '')

    def _get_ai_runtime_config(self) -> tuple[str, str, str | None, str, int, int]:
        """Lit la configuration IA depuis ir.config_parameter / variables d'environnement sans clé en dur."""
        icp = self.env['ir.config_parameter'].sudo()
        provider = self.ai_provider or icp.get_param('ensiasd_ai.provider', 'gemini')
        model = self.ai_model or icp.get_param('ensiasd_ai.model') or DEFAULT_MODELS.get(provider, '')
        ollama_url = icp.get_param('ensiasd_ai.ollama_url', DEFAULT_OLLAMA_URL)
        timeout = int(icp.get_param('ensiasd_ai.timeout', '45'))
        max_chars = int(icp.get_param('ensiasd_ai.max_chars', '24000'))

        env_var_name = ENV_KEY_MAP.get(provider, '')
        api_key = icp.get_param('ensiasd_ai.api_key') or (os.environ.get(env_var_name) if env_var_name else None)
        return provider, model, api_key, ollama_url, timeout, max_chars

    def action_generate_ai_summary(self):
        """Extrait le texte du support déposé et génère le résumé via le modèle d'IA configuré."""
        for rec in self:
            if not rec.attachment_file:
                raise UserError(_("Veuillez d'abord déposer un support de cours."))

            t0 = time.monotonic()
            try:
                raw_bytes = base64.b64decode(rec.attachment_file)
                extracted = extract_text_from_bytes(raw_bytes, rec.attachment_filename or '')
                provider, model, api_key, ollama_url, timeout, max_chars = rec._get_ai_runtime_config()
                prompt = build_summary_prompt(
                    rec.module_id.name,
                    rec.filiere_id.name,
                    extracted,
                    max_chars=max_chars,
                )
                summary_text, _duration = call_llm(
                    provider=provider,
                    model=model,
                    prompt=prompt,
                    api_key=api_key,
                    ollama_url=ollama_url,
                    timeout=timeout,
                )
                elapsed = round(time.monotonic() - t0, 2)

                rec.write({
                    'extracted_text': extracted,
                    'ai_model': model,
                    'summary_plain': summary_text,
                    'ai_summary': format_summary_html(summary_text),
                    'state': 'generated',
                    'generated_at': fields.Datetime.now(),
                    'generation_duration': elapsed,
                    'error_message': False,
                })
            except Exception as exc:
                elapsed = round(time.monotonic() - t0, 2)
                rec.write({
                    'state': 'error',
                    'generation_duration': elapsed,
                    'error_message': str(exc),
                })
                raise UserError(_("Échec de génération du résumé IA : %s") % str(exc))
        return True
