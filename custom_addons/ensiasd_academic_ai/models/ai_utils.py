# -*- coding: utf-8 -*-
"""Fonctions pures (sans dépendance Odoo) du service de résumé de cours par IA.

Ce fichier est volontairement indépendant d'Odoo afin d'être réutilisé :
- par le modèle ``ensiasd.course.material`` (bouton « Générer le résumé IA ») ;
- par le script d'évaluation ``scripts/evaluate_summaries.py`` (tests hors Odoo).
"""
import base64
import html
import io
import os
import time
import xml.etree.ElementTree as ET
import zipfile

import requests

try:  # Odoo récent embarque pypdf ; les anciennes versions PyPDF2
    from pypdf import PdfReader
except ImportError:  # pragma: no cover
    from PyPDF2 import PdfReader

DEFAULT_OLLAMA_URL = 'http://localhost:11434/api/generate'
DEFAULT_MODELS = {
    'gemini': 'gemini-2.5-flash',
    'groq': 'llama-3.3-70b-versatile',
    'openai': 'gpt-4o-mini',
    'ollama': 'llama3.2',
}
ENV_KEY_MAP = {
    'gemini': 'GEMINI_API_KEY',
    'groq': 'GROQ_API_KEY',
    'openai': 'OPENAI_API_KEY',
}


def to_raw_bytes(value) -> bytes:
    """Renvoie les octets réels d'un champ Binary Odoo, y compris Odoo 20.

    Odoo 20 peut renvoyer un BinaryValueAttachment : son contenu brut est
    accessible via ``value.content``. Les valeurs issues de read()/RPC
    peuvent aussi être un dict contenant le contenu encodé en base64.
    """
    if not value:
        return b''

    # Odoo 20 : BinaryValue / BinaryValueAttachment expose les octets bruts
    # via .content. Ne jamais appeler startswith() sur l'objet lui-même.
    if hasattr(value, 'content'):
        content = value.content
        return bytes(content) if content else b''

    # Certaines lectures (read()/RPC) renvoient un dictionnaire sérialisable.
    if isinstance(value, dict):
        value = value.get('content') or b''
        if not value:
            return b''

    if isinstance(value, str):
        value = value.encode('ascii', errors='strict')

    if isinstance(value, (bytearray, memoryview)):
        value = bytes(value)

    if not isinstance(value, bytes):
        raise TypeError(
            "Type de fichier binaire non pris en charge : %s" % type(value).__name__
        )

    # Octets bruts PDF/DOCX : ne pas les décoder une seconde fois.
    if value.startswith((b'%PDF', b'PK\\x03\\x04')):
        return value

    try:
        return base64.b64decode(value, validate=True)
    except Exception:
        # Octets bruts d'un fichier texte ou autre format non base64.
        return value


def extract_text_from_bytes(raw_bytes: bytes, filename: str) -> str:
    """Extrait le texte brut d'un support de cours (.pdf, .docx, .txt, .md)."""
    if not raw_bytes:
        raise ValueError("Le fichier de support de cours est vide.")

    ext = os.path.splitext((filename or '').lower())[1]
    if ext == '.pdf':
        try:
            reader = PdfReader(io.BytesIO(raw_bytes), strict=False)
            pages_text = []
            for page in reader.pages:
                try:
                    pages_text.append((page.extract_text() or '').strip())
                except Exception:  # une page illisible ne bloque pas les autres
                    continue
        except Exception as exc:  # PDF tronqué, corrompu, protégé...
            raise ValueError(
                "Impossible de lire ce PDF (fichier incomplet, corrompu ou protégé : %s). "
                "Ré-exportez le cours en PDF (ou en DOCX/TXT) puis rejoignez-le à nouveau." % exc
            ) from exc
        text = "\n\n".join(p for p in pages_text if p)
    elif ext == '.docx':
        try:
            with zipfile.ZipFile(io.BytesIO(raw_bytes)) as zf:
                xml_bytes = zf.read('word/document.xml')
        except (zipfile.BadZipFile, KeyError) as exc:
            raise ValueError("Impossible de lire ce fichier DOCX (corrompu ou format invalide).") from exc
        root = ET.fromstring(xml_bytes)
        paragraphs = []
        for p_node in root.iter():
            if p_node.tag.endswith('}p'):
                texts = [t_node.text for t_node in p_node.iter() if t_node.tag.endswith('}t') and t_node.text]
                if texts:
                    paragraphs.append("".join(texts))
        text = "\n".join(paragraphs)
    elif ext in ('.txt', '.md', '.csv'):
        text = raw_bytes.decode('utf-8', errors='replace')
    else:
        raise ValueError(f"Format non supporté '{ext or 'inconnu'}'. Formats acceptés : .pdf, .docx, .txt, .md.")

    cleaned = text.strip()
    if not cleaned:
        raise ValueError("Aucun texte exploitable n'a pu être extrait de ce document (PDF scanné ou vide).")
    return cleaned


def build_summary_prompt(module_name: str, filiere_name: str, text: str, max_chars: int = 24000) -> str:
    """Construit un prompt pédagogique structuré pour résumer un support de cours."""
    truncated = text[:max_chars]
    note_troncature = "\n[Note : document tronqué à la fenêtre maximale configurée.]" if len(text) > max_chars else ""
    return (
        f"Tu es un assistant pédagogique universitaire pour l'ENSIASD Taroudant.\n"
        f"Filière : {filiere_name or 'N/A'} | Module : {module_name or 'N/A'}.\n"
        f"Résume fidèlement le support de cours ci-dessous en français, sans inventer d'informations :\n"
        f"1. Objectifs du cours\n"
        f"2. Concepts clés et définitions\n"
        f"3. Points essentiels à retenir pour le contrôle / examen\n"
        f"4. Limites éventuelles du résumé (si formules, schémas ou parties sont absents du texte extrait)\n\n"
        f"--- DÉBUT DU SUPPORT ---\n{truncated}{note_troncature}\n--- FIN DU SUPPORT ---"
    )


def build_provider_request(
    provider: str,
    model: str,
    prompt: str,
    api_key: str | None = None,
    ollama_url: str = DEFAULT_OLLAMA_URL,
) -> tuple[str, dict[str, str], dict]:
    """Prépare (url, headers, json_payload) pour Gemini, Groq, OpenAI ou Ollama sans stocker de clé en dur."""
    provider_norm = (provider or 'gemini').strip().lower()
    model_name = (model or DEFAULT_MODELS.get(provider_norm, '')).strip()

    if provider_norm == 'ollama':
        url = (ollama_url or DEFAULT_OLLAMA_URL).strip()
        headers = {'Content-Type': 'application/json'}
        payload = {
            'model': model_name,
            'prompt': prompt,
            'stream': False,
        }
        return url, headers, payload

    if not api_key:
        raise ValueError(
            f"Aucune clé API configurée pour le fournisseur '{provider_norm}'. "
            f"Renseignez le paramètre système 'ensiasd_ai.api_key' dans Odoo ou la variable d'environnement {ENV_KEY_MAP.get(provider_norm, '')}."
        )

    if provider_norm == 'gemini':
        url = f"https://generativelanguage.googleapis.com/v1beta/models/{model_name}:generateContent"
        headers = {
            'Content-Type': 'application/json',
            'x-goog-api-key': api_key,
        }
        payload = {
            'contents': [{'parts': [{'text': prompt}]}],
            'generationConfig': {'temperature': 0.2},
        }
        return url, headers, payload

    if provider_norm in ('groq', 'openai'):
        url = (
            "https://api.groq.com/openai/v1/chat/completions"
            if provider_norm == 'groq'
            else "https://api.openai.com/v1/chat/completions"
        )
        headers = {
            'Content-Type': 'application/json',
            'Authorization': f"Bearer {api_key}",
        }
        payload = {
            'model': model_name,
            'messages': [
                {'role': 'system', 'content': "Assistant pédagogique de synthèse de cours universitaires."},
                {'role': 'user', 'content': prompt},
            ],
            'temperature': 0.2,
        }
        return url, headers, payload

    raise ValueError(f"Fournisseur IA non supporté : {provider_norm}")


def parse_provider_response(provider: str, response_json: dict) -> str:
    """Extrait le texte généré depuis la réponse JSON du fournisseur IA."""
    provider_norm = (provider or 'gemini').strip().lower()
    if provider_norm == 'gemini':
        candidates = response_json.get('candidates') or []
        parts = ((candidates[0].get('content') or {}).get('parts') or []) if candidates else []
        text = "".join(p.get('text', '') for p in parts).strip()
    elif provider_norm in ('groq', 'openai'):
        choices = response_json.get('choices') or []
        text = ((choices[0].get('message') or {}).get('content') or '').strip() if choices else ''
    elif provider_norm == 'ollama':
        text = (response_json.get('response') or '').strip()
    else:
        raise ValueError(f"Fournisseur IA non supporté : {provider_norm}")

    if not text:
        raise ValueError("La réponse du modèle IA ne contient aucun texte exploitable.")
    return text


def format_summary_html(summary_text: str) -> str:
    """Convertit le résumé texte en HTML sûr et lisible dans Odoo."""
    lines = []
    for raw_line in (summary_text or '').splitlines():
        escaped = html.escape(raw_line.strip())
        if not escaped:
            continue
        lines.append(f"<p>{escaped}</p>")
    return "\n".join(lines) if lines else "<p></p>"


RETRY_STATUS = (429, 500, 502, 503, 504)


def call_llm(provider, model, prompt, api_key=None, ollama_url=DEFAULT_OLLAMA_URL, timeout=45, retries=2):
    """Appelle le fournisseur IA et renvoie ``(texte_resume, duree_secondes)``.

    Un nouvel essai (avec pause) est fait en cas de limite de débit (429) ou
    d'erreur serveur temporaire, fréquentes sur les offres gratuites.
    """
    url, headers, payload = build_provider_request(provider, model, prompt, api_key, ollama_url)
    t0 = time.monotonic()
    last_exc = None
    for attempt in range(retries + 1):
        resp = requests.post(url, headers=headers, json=payload, timeout=timeout)
        if resp.status_code in RETRY_STATUS and attempt < retries:
            time.sleep(2 * (attempt + 1))
            continue
        try:
            resp.raise_for_status()
        except requests.HTTPError as exc:
            last_exc = exc
            detail = (resp.text or '')[:300]
            raise ValueError(f"Erreur HTTP {resp.status_code} du fournisseur '{provider}' : {detail}") from exc
        return parse_provider_response(provider, resp.json()), round(time.monotonic() - t0, 2)
    raise ValueError(f"Échec de l'appel au fournisseur '{provider}' : {last_exc}")
