# -*- coding: utf-8 -*-
"""Évaluation du service de résumé de cours (hors Odoo).

Usage :
    python scripts/evaluate_summaries.py --provider offline          # baseline extractive, sans clé ni internet
    python scripts/evaluate_summaries.py --provider gemini           # clé GEMINI_API_KEY dans .env
    python scripts/evaluate_summaries.py --provider ollama --model llama3.2

Pour chaque cours de ``tests/sample_courses`` : extraction du texte, résumé, puis mesures objectives
(couverture des notions clés, chiffres inventés, taux de compression, durée). Une grille de notation
manuelle (fidélité, complétude, clarté, utilité) est générée dans ``docs/evaluation/grille_notation_manuelle.xlsx``.
"""
import argparse
import csv
import importlib.util
import json
import os
import re
import sys
import unicodedata
from collections import Counter
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
COURSES = ROOT / "tests" / "sample_courses"
OUT = ROOT / "docs" / "evaluation"
AI_UTILS = ROOT / "custom_addons" / "ensiasd_academic_ai" / "models" / "ai_utils.py"


def load_ai_utils():
    spec = importlib.util.spec_from_file_location("ai_utils", AI_UTILS)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


def load_env():
    env = ROOT / ".env"
    if env.exists():
        for line in env.read_text(encoding="utf-8").splitlines():
            if "=" in line and not line.strip().startswith("#"):
                k, v = line.split("=", 1)
                os.environ.setdefault(k.strip(), v.strip().strip('"').strip("'"))


def norm(s):
    s = unicodedata.normalize("NFKD", s.lower())
    return "".join(c for c in s if not unicodedata.combining(c))


STOP = set("le la les de des du un une et en a au aux pour par sur dans que qui est sont ce cette ces il elle on se ne pas plus ou avec sans son sa ses leur leurs d l s".split())


def offline_summary(text, n_sentences=8):
    """Baseline extractive : phrases les mieux notées par fréquence des mots (aucune IA générative)."""
    sentences = [s.strip() for s in re.split(r"(?<=[.!?])\s+|\n+", text) if len(s.strip()) > 30]
    freq = Counter(w for w in re.findall(r"\w+", norm(text)) if w not in STOP and len(w) > 3)
    scored = []
    for i, s in enumerate(sentences):
        words = [w for w in re.findall(r"\w+", norm(s)) if w not in STOP and len(w) > 3]
        if words:
            scored.append((sum(freq[w] for w in words) / (len(words) ** 0.6), i, s))
    top = sorted(sorted(scored, reverse=True)[:n_sentences], key=lambda t: t[1])
    return "\n".join(f"- {s}" for _, _, s in top)


def numbers(s):
    return set(re.findall(r"\d+(?:[.,]\d+)?", s))


def evaluate(provider, model, timeout):
    ai = load_ai_utils()
    kw = json.loads((COURSES / "expected_keywords.json").read_text(encoding="utf-8"))
    api_key = os.environ.get(ai.ENV_KEY_MAP.get(provider, ""), None) if provider != "offline" else None
    model = model or ai.DEFAULT_MODELS.get(provider, "baseline-extractive")
    rows, summaries = [], {}
    for fname, expected in kw.items():
        path = COURSES / fname
        row = {"cours": fname, "fournisseur": provider, "modele": model, "statut": "OK", "erreur": ""}
        try:
            text = ai.extract_text_from_bytes(path.read_bytes(), fname)
            row["caracteres_source"] = len(text)
            row["tronque"] = "oui" if len(text) > 24000 else "non"
            if provider == "offline":
                import time
                t0 = time.monotonic()
                summary = offline_summary(text)
                dur = round(time.monotonic() - t0, 3)
            else:
                prompt = ai.build_summary_prompt(Path(fname).stem, "N/A", text)
                summary, dur = ai.call_llm(provider, model, prompt, api_key=api_key, timeout=timeout)
            summaries[fname] = summary
            ns, nt = norm(summary), norm(text)
            found = [k for k in expected if norm(k) in ns]
            row.update({
                "caracteres_resume": len(summary),
                "compression_%": round(100 * len(summary) / max(len(text), 1), 1),
                "notions_attendues": len(expected),
                "notions_retrouvees": len(found),
                "couverture_%": round(100 * len(found) / len(expected), 1),
                "notions_manquantes": "; ".join(k for k in expected if k not in found),
                "chiffres_absents_du_source": ", ".join(sorted(n for n in numbers(summary) if n not in numbers(text) and n not in "1234")),
                "duree_s": dur,
            })
        except Exception as exc:  # noqa: BLE001
            row.update({"statut": "ERREUR", "erreur": str(exc)[:200]})
        rows.append(row)
    return rows, summaries


def write_outputs(provider, rows, summaries):
    OUT.mkdir(parents=True, exist_ok=True)
    cols = ["cours", "fournisseur", "modele", "statut", "caracteres_source", "tronque", "caracteres_resume", "compression_%",
            "notions_attendues", "notions_retrouvees", "couverture_%", "notions_manquantes", "chiffres_absents_du_source",
            "duree_s", "erreur"]
    with open(OUT / f"resultats_{provider}.csv", "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=cols, delimiter=";")
        w.writeheader()
        for r in rows:
            w.writerow({c: r.get(c, "") for c in cols})
    md = [f"# Résumés générés — {provider}\n"]
    for k, v in summaries.items():
        md.append(f"## {k}\n\n{v}\n")
    (OUT / f"resumes_{provider}.md").write_text("\n".join(md), encoding="utf-8")


def write_grid(rows_by_provider=None):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    wb = Workbook()
    ws = wb.active
    ws.title = "Grille"
    head = ["Cours", "Fournisseur / modèle", "Fidélité (1-5)", "Complétude (1-5)", "Clarté (1-5)", "Utilité pour réviser (1-5)", "Erreurs ou inventions constatées", "Évaluateur"]
    ws.append(head)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1F4E78")
    for fname in json.loads((COURSES / "expected_keywords.json").read_text(encoding="utf-8")):
        ws.append([fname, "", "", "", "", "", "", ""])
    for col, wdt in zip("ABCDEFGH", (38, 24, 14, 16, 12, 24, 50, 14)):
        ws.column_dimensions[col].width = wdt
    ws2 = wb.create_sheet("Barème")
    for line in [["Critère", "5", "3", "1"],
                 ["Fidélité", "Aucune information inventée", "1 à 2 approximations", "Contenu inventé ou faux"],
                 ["Complétude", "Toutes les notions clés", "La moitié des notions", "Peu de notions"],
                 ["Clarté", "Structuré et lisible", "Compréhensible mais confus", "Illisible"],
                 ["Utilité", "Permet de réviser seul", "Utile avec le cours", "Inutilisable"]]:
        ws2.append(line)
    wb.save(OUT / "grille_notation_manuelle.xlsx")


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--provider", default="offline", choices=["offline", "gemini", "groq", "openai", "ollama"])
    ap.add_argument("--model", default=None)
    ap.add_argument("--timeout", type=int, default=90)
    a = ap.parse_args()
    load_env()
    rows, sums = evaluate(a.provider, a.model, a.timeout)
    write_outputs(a.provider, rows, sums)
    write_grid()
    print(f"{'cours':40} {'statut':8} {'couv.%':>7} {'compr.%':>8} {'durée':>7}")
    for r in rows:
        print(f"{r['cours']:40} {r['statut']:8} {r.get('couverture_%',''):>7} {r.get('compression_%',''):>8} {r.get('duree_s',''):>7}  {r['erreur']}")
    print(f"\nRésultats : {OUT}")
