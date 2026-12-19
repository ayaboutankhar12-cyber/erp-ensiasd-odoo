# -*- coding: utf-8 -*-
"""Génère docs/rapport/Rapport_ERP_ENSIASD.pdf (max 25 pages).

1. Renseignez docs/report_config.json (noms, lien GitHub, répartition, résultats de recette).
2. Déposez vos captures dans docs/screenshots/ (noms listés dans docs/captures_a_faire.md).
3. Lancez : python scripts/build_report.py
Les résultats d'évaluation IA (docs/evaluation/resultats_*.csv) sont intégrés automatiquement.
"""
import csv
import json
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch
from pypdf import PdfReader
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.platypus import (Image, KeepTogether, PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle)

ROOT = Path(__file__).resolve().parents[1]
CFG = json.loads((ROOT / "docs" / "report_config.json").read_text(encoding="utf-8"))
SHOTS = ROOT / "docs" / "screenshots"
ARCH = ROOT / "docs" / "architecture"
EVAL = ROOT / "docs" / "evaluation"
OUT = ROOT / "docs" / "rapport" / "Rapport_ERP_ENSIASD.pdf"
BLUE = colors.HexColor("#1F4E78")

ss = getSampleStyleSheet()
body = ParagraphStyle("b", parent=ss["BodyText"], fontName="Helvetica", fontSize=10, leading=14, alignment=TA_JUSTIFY, spaceAfter=5)
h1 = ParagraphStyle("h1", parent=ss["Heading1"], fontName="Helvetica-Bold", fontSize=16, textColor=BLUE, spaceBefore=6, spaceAfter=8, keepWithNext=1)
h2 = ParagraphStyle("h2", parent=ss["Heading2"], fontName="Helvetica-Bold", fontSize=12, textColor=BLUE, spaceBefore=8, spaceAfter=4, keepWithNext=1)
cap = ParagraphStyle("c", parent=body, fontSize=8.5, leading=11, alignment=TA_CENTER, textColor=colors.HexColor("#444444"))
cell = ParagraphStyle("cell", parent=body, fontSize=8.5, leading=10.5, alignment=0, spaceAfter=0)
cellb = ParagraphStyle("cellb", parent=cell, fontName="Helvetica-Bold", textColor=colors.white)
bul = ParagraphStyle("bul", parent=body, leftIndent=14, bulletIndent=4, spaceAfter=2)


def P(t): return Paragraph(t, body)
def H1(t): return Paragraph(t, h1)
def H2(t): return Paragraph(t, h2)
def B(items): return [Paragraph(i, bul, bulletText="\u2022") for i in items]


def table(rows, widths, header=True):
    data = [[Paragraph(str(c), cellb if (header and r == 0) else cell) for c in row] for r, row in enumerate(rows)]
    t = Table(data, colWidths=[w * cm for w in widths], repeatRows=1 if header else 0)
    st = [("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#999999")), ("VALIGN", (0, 0), (-1, -1), "TOP"),
          ("LEFTPADDING", (0, 0), (-1, -1), 4), ("RIGHTPADDING", (0, 0), (-1, -1), 4)]
    if header:
        st += [("BACKGROUND", (0, 0), (-1, 0), BLUE)]
        st += [("BACKGROUND", (0, i), (-1, i), colors.HexColor("#F2F6FA")) for i in range(2, len(rows), 2)]
    t.setStyle(TableStyle(st))
    return t


def fig(filename, caption, height=7.0, folder=SHOTS):
    path = folder / filename
    if path.exists():
        from PIL import Image as PI
        w, h = PI.open(path).size
        width = min(16.0, height * w / h)
        img = Image(str(path), width=width * cm, height=width * h / w * cm)
        return KeepTogether([img, Paragraph(caption, cap), Spacer(1, 6)])
    box = Table([[Paragraph(f"<b>CAPTURE À INSÉRER</b><br/>Fichier attendu : docs/screenshots/{filename}", ParagraphStyle("ph", parent=cell, alignment=TA_CENTER, textColor=colors.HexColor("#7F6000")))]],
                colWidths=[16 * cm], rowHeights=[2.6 * cm])
    box.setStyle(TableStyle([("BOX", (0, 0), (-1, -1), 1, colors.HexColor("#BF9000")), ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#FFF2CC")), ("VALIGN", (0, 0), (-1, -1), "MIDDLE")]))
    return KeepTogether([box, Paragraph(caption, cap), Spacer(1, 6)])


# ------------------------------------------------------------------ schémas
def box(ax, x, y, w, h, text, fc="#DDEBF7", ec="#1F4E78", fs=9):
    ax.add_patch(FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0.02", fc=fc, ec=ec, lw=1.2))
    ax.text(x + w / 2, y + h / 2, text, ha="center", va="center", fontsize=fs)


def make_diagrams():
    ARCH.mkdir(parents=True, exist_ok=True)
    fig_, ax = plt.subplots(figsize=(10, 5.6)); ax.axis("off"); ax.set_xlim(0, 10); ax.set_ylim(0, 5.6)
    box(ax, 0.2, 4.4, 2.8, 0.8, "Etudiant\n(navigateur)", "#E2EFDA", "#548235"); box(ax, 3.6, 4.4, 2.8, 0.8, "Professeur\n(navigateur)", "#E2EFDA", "#548235"); box(ax, 7.0, 4.4, 2.8, 0.8, "Administration\n(navigateur)", "#E2EFDA", "#548235")
    box(ax, 0.2, 2.2, 9.6, 1.7, "", "#F2F2F2", "#7F7F7F")
    ax.text(5, 3.7, "Serveur Odoo 20 Community (Python) - http://localhost:8069", ha="center", fontsize=9, fontweight="bold")
    box(ax, 0.4, 2.4, 2.1, 0.9, "Modules standard\nContacts / Employes\nCalendrier / eLearning", fs=8)
    box(ax, 2.7, 2.4, 3.6, 0.9, "Module ensiasd_academic_ai\nfilieres, etudiants, profs, modules,\nhoraires, evaluations, notes, supports", "#FFF2CC", "#BF9000", fs=8)
    box(ax, 6.5, 2.4, 3.1, 0.9, "ai_utils.py\nextraction texte + prompt\n+ appel fournisseur IA", "#FFF2CC", "#BF9000", fs=8)
    box(ax, 0.2, 0.3, 3.0, 1.0, "PostgreSQL 16\nbase ensiasd_erp", "#DDEBF7"); box(ax, 3.6, 0.3, 3.0, 1.0, "Scripts ETL Python\nnettoyage + import XML-RPC", "#FCE4D6", "#C55A11"); box(ax, 7.0, 0.3, 2.8, 1.0, "API IA (Gemini, Groq,\nOpenAI) ou Ollama local", "#E4DFEC", "#7030A0")
    for x in (1.6, 5.0, 8.4): ax.annotate("", xy=(x, 3.9), xytext=(x, 4.4), arrowprops=dict(arrowstyle="<->", color="#555"))
    ax.annotate("", xy=(1.7, 1.3), xytext=(1.7, 2.2), arrowprops=dict(arrowstyle="<->", color="#555"))
    ax.annotate("", xy=(5.0, 2.2), xytext=(5.0, 1.3), arrowprops=dict(arrowstyle="->", color="#C55A11"))
    ax.annotate("", xy=(8.4, 1.3), xytext=(8.4, 2.2), arrowprops=dict(arrowstyle="<->", color="#7030A0"))
    fig_.savefig(ARCH / "architecture.png", dpi=170, bbox_inches="tight"); plt.close(fig_)

    fig_, ax = plt.subplots(figsize=(10, 5.6)); ax.axis("off"); ax.set_xlim(0, 10); ax.set_ylim(0, 5.6)
    ents = {"filiere": (4.0, 4.5, "ensiasd.filiere\ncode, name, semestre"), "student": (0.2, 3.0, "ensiasd.student\nstudent_code, partner_id\nuser_id, filiere_id"),
            "prof": (7.0, 3.0, "ensiasd.professor\nprof_code, employee_id\npartner_id, user_id"), "module": (4.0, 3.0, "ensiasd.module\nofficial_code\nfiliere_id, professor_id"),
            "grade": (0.2, 1.2, "ensiasd.grade\ncontrol/exam_score\nfinal 40/60, résultat"), "sched": (7.0, 1.2, "ensiasd.schedule\njour, heures, salle\ntype CM/TD/TP"),
            "assess": (4.0, 1.2, "ensiasd.assessment\ncontrole / examen\nsurveillant, date"), "mat": (4.0, 0.0, "ensiasd.course.material\nfichier, résumé IA, état")}
    for k, (x, y, t) in ents.items():
        box(ax, x, y, 2.6, 0.9, t, "#FFF2CC" if k == "mat" else "#DDEBF7", "#BF9000" if k == "mat" else "#1F4E78", fs=7.5)
    def link(a, b, txt=""):
        (x1, y1, _), (x2, y2, _) = ents[a], ents[b]
        ax.annotate("", xy=(x2 + 1.3, y2 + 0.45), xytext=(x1 + 1.3, y1 + 0.45), arrowprops=dict(arrowstyle="-", color="#555"))
    for a, b in [("student", "filiere"), ("module", "filiere"), ("module", "prof"), ("grade", "student"), ("grade", "module"), ("sched", "module"), ("sched", "prof"), ("assess", "module"), ("mat", "module")]:
        link(a, b)
    ax.text(5, 5.5, "Modèle de données (extrait) - Many2one vers Contacts (res.partner), Employés (hr.employee), Calendrier (calendar.event)", ha="center", fontsize=8)
    fig_.savefig(ARCH / "modele_donnees.png", dpi=170, bbox_inches="tight"); plt.close(fig_)

    names = ["etudiants", "professeurs", "modules", "horaires", "controles", "examens", "notes"]
    init = [35, 13, 18, 53, 17, 18, 277]; rej = [3, 1, 1, 3, 1, 1, 5]; cor = [7, 3, 3, 5, 4, 5, 6]
    fig_, ax = plt.subplots(figsize=(8, 3.4)); xs = range(len(names)); w = 0.38
    ax.bar([x - w / 2 for x in xs], cor, w, label="lignes corrigées", color="#2E75B6"); ax.bar([x + w / 2 for x in xs], rej, w, label="lignes rejetées", color="#C00000")
    ax.set_xticks(list(xs)); ax.set_xticklabels(names, fontsize=8); ax.legend(fontsize=8); ax.set_title("Contrôle qualité de la migration (par fichier Excel)", fontsize=10)
    fig_.savefig(ARCH / "qualite_migration.png", dpi=170, bbox_inches="tight"); plt.close(fig_)


def eval_rows():
    res = {}
    for f in sorted(EVAL.glob("resultats_*.csv")):
        with open(f, encoding="utf-8-sig") as fh:
            res[f.stem.replace("resultats_", "")] = list(csv.DictReader(fh, delimiter=";"))
    return res


def eval_chart(res):
    fig_, ax = plt.subplots(figsize=(8, 3.4)); courses = [r["cours"].split(".")[0][:14] for r in next(iter(res.values()))]
    n = len(res); w = 0.8 / n
    for i, (prov, rows) in enumerate(res.items()):
        vals = [float(r["couverture_%"]) if r["couverture_%"] else 0 for r in rows]
        ax.bar([x + i * w for x in range(len(courses))], vals, w, label=("baseline extractive (sans IA)" if prov == "offline" else prov))
    ax.set_xticks([x + w * (n - 1) / 2 for x in range(len(courses))]); ax.set_xticklabels(courses, fontsize=7); ax.set_ylabel("% notions clés retrouvées", fontsize=8); ax.set_ylim(0, 105); ax.legend(fontsize=8)
    ax.set_title("Couverture des notions clés par cours", fontsize=10)
    fig_.savefig(ARCH / "evaluation_couverture.png", dpi=170, bbox_inches="tight"); plt.close(fig_)


# ------------------------------------------------------------------ contenu
def build():
    make_diagrams(); res = eval_rows(); eval_chart(res)
    S = []
    # page de garde
    S += [Spacer(1, 4 * cm), Paragraph("ENSIASD Taroudant", ParagraphStyle("t0", parent=h1, alignment=TA_CENTER, fontSize=14)),
          Paragraph(CFG["titre"], ParagraphStyle("t1", parent=h1, alignment=TA_CENTER, fontSize=24, leading=30)),
          Spacer(1, 6), Paragraph(CFG["sous_titre"], ParagraphStyle("t2", parent=body, alignment=TA_CENTER, fontSize=12)), Spacer(1, 2 * cm)]
    S.append(table([["Équipe", "Rôle principal"]] + [[m["nom"], m["taches"]] for m in CFG["membres"]], [6, 10]))
    S += [Spacer(1, 1 * cm), P(f"Année universitaire {CFG['annee']} - Encadrant : {CFG['encadrant']}"), P(f"Code source : <b>{CFG['lien_code_source']}</b>"), PageBreak()]

    # 1 cadrage
    S += [H1("1. Cadrage et analyse des besoins"),
          P("L'ENSIASD Taroudant gère sa scolarité avec sept fichiers Excel dispersés. Ce projet remplace ces fichiers par un ERP Odoo qui centralise étudiants, professeurs, modules, emplois du temps, contrôles, examens et notes, et offre aux étudiants un résumé de cours généré par intelligence artificielle. Notre équipe joue le rôle d'intégrateur."),
          H2("1.1 Acteurs"),
          table([["Acteur", "Besoins principaux"],
                 ["Administration / scolarité", "Créer et corriger étudiants, modules, plannings, calendriers; contrôler les notes; configurer l'IA; obtenir des statistiques."],
                 ["Professeur", "Consulter son emploi du temps et ses surveillances; saisir les notes de ses modules; déposer un support de cours et générer son résumé."],
                 ["Étudiant", "Consulter ses notes, son emploi du temps, les dates de contrôles et d'examens de sa filière, et les résumés de cours publiés."],
                 ["Direction", "Disposer de données fiables et centralisées (taux de validation, charge des professeurs)."]], [4, 12]),
          H2("1.2 Processus actuels et limites des fichiers Excel"),
          P("Chaque fichier est tenu séparément : l'identité d'un étudiant, sa filière et ses notes sont recopiées à plusieurs endroits. Nous avons mesuré cet état sur nos données de départ : sur 431 lignes, 11 doublons, 18 valeurs manquantes et 26 formats incohérents (dates, téléphones, casse) ont été détectés."),
          ] + B(["<b>Doublons et incohérences</b> : un même étudiant ou module peut exister plusieurs fois avec des écritures différentes.",
                 "<b>Aucun contrôle d'intégrité</b> : une note peut référencer un étudiant ou un module inexistant (nous en avons trouvé dans nos fichiers).",
                 "<b>Pas de droits d'accès</b> : quiconque ouvre le fichier voit toutes les notes.",
                 "<b>Pas de calcul automatique fiable</b> : la note finale (40 % contrôle + 60 % examen) est saisie ou calculée à la main.",
                 "<b>Pas de traçabilité</b> : impossible de savoir qui a modifié quoi et quand.",
                 "<b>Conflits d'emploi du temps</b> (professeur ou salle occupé) découverts trop tard."]) + [
          H2("1.3 Besoins fonctionnels"),
          ] + B(["BF1 - Gérer filières, étudiants, professeurs et modules avec identifiants uniques.",
                 "BF2 - Gérer les horaires (CM/TD/TP, groupes G1/G2/Tous) et signaler les chevauchements.",
                 "BF3 - Gérer les calendriers de contrôles et d'examens avec professeurs responsables et surveillants, et les publier dans le Calendrier Odoo.",
                 "BF4 - Gérer les notes : calcul automatique de la note finale (CC 40 % + Examen 60 %) et du résultat (validé si note >= 12/20).",
                 "BF5 - Permettre au professeur de déposer un support de cours (PDF, DOCX, TXT, MD) et de générer un résumé par IA.",
                 "BF6 - Permettre à l'étudiant de consulter les résumés publiés de sa filière.",
                 "BF7 - Importer les anciennes données avec un journal des lignes corrigées et rejetées."]) + [
          H2("1.4 Besoins non fonctionnels"),
          ] + B(["<b>Sécurité</b> : trois rôles, règles de lecture par ligne, aucune clé d'API dans le code.",
                 "<b>Fiabilité</b> : contraintes d'unicité, notes bornées entre 0 et 20, import relançable sans doublon.",
                 "<b>Performance</b> : résumé généré en quelques secondes à dizaines de secondes (délai d'attente configurable, 45 s par défaut).",
                 "<b>Maintenabilité</b> : module Odoo unique, code documenté, tests automatisés.",
                 "<b>Confidentialité</b> : possibilité d'utiliser un modèle local (Ollama) pour que les supports ne quittent pas l'école.",
                 "<b>Ergonomie</b> : interface Odoo standard, en français."]) + [PageBreak()]

    # 2 conception
    S += [H1("2. Conception de la solution"),
          H2("2.1 Choix des modules Odoo"),
          table([["Module", "Rôle dans le projet", "Justification"],
                 ["Contacts (contacts)", "Chaque étudiant et professeur a une fiche res.partner", "Coordonnées centralisées, réutilisables par les autres modules"],
                 ["Employés (hr)", "Chaque professeur a une fiche hr.employee", "Le professeur est un membre du personnel de l'école"],
                 ["Calendrier (calendar)", "Contrôles et examens créés comme événements", "Les utilisateurs voient les dates dans leur agenda"],
                 ["eLearning (website_slides)", "Lien optionnel module -> cours eLearning, support -> contenu", "Prépare la publication des supports sur le site"],
                 ["Discussion (mail)", "Suivi des modifications (chatter) sur notes, modules, supports", "Traçabilité exigée par les besoins non fonctionnels"],
                 ["ensiasd_academic_ai (personnalisé)", "Scolarité + résumé de cours par IA", "Fonctions absentes d'Odoo standard"]], [4, 6, 6]),
          Spacer(1, 6), P("Nous n'avons pas utilisé les modules Ventes, Comptabilité ou Stock : ils ne répondent à aucun besoin exprimé et alourdiraient la formation."),
          H2("2.2 Architecture"),
          fig("architecture.png", "Figure 1 - Architecture générale de la solution", 8.0, ARCH),
          P("Les trois profils accèdent à Odoo par le navigateur. Le module personnalisé s'appuie sur les modules standard, stocke ses données dans PostgreSQL et délègue la génération du résumé à un fournisseur d'IA externe ou local. Les scripts ETL sont indépendants : ils nettoient les fichiers Excel puis importent dans Odoo par XML-RPC."),
          H2("2.3 Modèle de données"),
          fig("modele_donnees.png", "Figure 2 - Modèle de données du module ensiasd_academic_ai", 8.0, ARCH),
          P("Les modèles utilisent des identifiants métier uniques (ETU001, PROF001, MOD001...) qui servent de clé d'import. Une contrainte vérifie qu'une note ne peut être attribuée qu'à un module de la filière de l'étudiant. Le calcul <i>note finale = 0,4 x contrôle + 0,6 x examen</i> est stocké et recalculé automatiquement."),
          H2("2.4 Rôles et droits d'accès"),
          table([["Objet", "Étudiant", "Professeur", "Administration"],
                 ["Filières, professeurs", "Lecture", "Lecture", "Tous droits"],
                 ["Étudiants", "Lecture de sa propre fiche", "Lecture", "Tous droits"],
                 ["Modules, horaires, évaluations", "Lecture de sa filière", "Lecture (modification de ses modules)", "Tous droits"],
                 ["Notes", "Lecture de ses notes uniquement", "Création/lecture/modification pour ses modules", "Tous droits"],
                 ["Supports de cours et résumés", "Lecture des supports publiés de sa filière", "Création/modification/suppression pour ses modules", "Tous droits"],
                 ["Paramètres IA", "Aucun", "Aucun", "Oui"]], [4.2, 3.8, 4.5, 3.5]),
          Spacer(1, 4), P("Ces règles sont appliquées par des groupes (res.groups) et des règles de domaine dans <i>security/ir.access.csv</i> : par exemple, un étudiant ne lit que les notes où <i>student_id.user_id = utilisateur connecté</i>."),
          PageBreak()]

    # 3 paramétrage
    S += [H1("3. Paramétrage d'Odoo"),
          P("L'environnement est Odoo 20.0 Community sous Windows (service nssm), PostgreSQL 16, base <i>ensiasd_erp</i>. Les modules standard installés sont Contacts, Employés, Calendrier et eLearning; le module personnalisé les déclare dans ses dépendances, ce qui garantit leur installation."),
          P("Paramétrage réalisé : création des trois groupes de sécurité (Étudiant, Professeur, Administration), menu <i>ENSIASD Scolarité &amp; IA</i> avec une entrée par objet métier, paramètres système IA (<i>ensiasd_ai.provider</i>, <i>model</i>, <i>timeout</i>, <i>max_chars</i>, <i>ollama_url</i>), comptes utilisateurs liés aux fiches étudiant et professeur (option <i>--create-users</i> de l'import)."),
          fig("01_modules_installes.png", "Figure 3 - Modules installés dans Odoo", 5.0),
          fig("04_menu_ensiasd.png", "Figure 4 - Menu principal du module ENSIASD", 5.0),
          fig("02_contact_etudiant.png", "Figure 5 - Fiche étudiant reliée à un Contact Odoo", 5.0),
          fig("03_employe_professeur.png", "Figure 6 - Fiche professeur reliée à un Employé Odoo", 5.0),
          PageBreak()]

    # 4 module
    S += [H1("4. Module personnalisé : ensiasd_academic_ai"),
          P("Le module est absent d'Odoo standard. Il contient 8 modèles, 9 vues XML, 3 groupes de droits et le service de résumé de cours par IA."),
          H2("4.1 Fonction de résumé de cours"),
          ] + B(["<b>Dépôt</b> : le professeur crée un <i>support de cours</i>, rattaché à son module, et joint un fichier PDF, DOCX, TXT ou MD.",
                 "<b>Action</b> : le bouton <i>Générer le résumé IA</i> (réservé professeur et administration) lance <i>action_generate_ai_summary</i>.",
                 "<b>Traitement</b> : extraction du texte, construction du prompt, appel du fournisseur, enregistrement du résumé (texte et HTML), du modèle utilisé, de la date et de la durée.",
                 "<b>Consultation</b> : l'étudiant ouvre le support publié de sa filière et lit l'onglet <i>Résumé généré par IA</i>.",
                 "<b>Erreurs</b> : l'état passe à <i>Erreur</i>, le message est conservé et affiché dans un bandeau rouge."]) + [
          fig("08_support_cours_depot.png", "Figure 7 - Dépôt d'un support de cours et bouton de génération", 5.5),
          fig("09_resume_ia_genere.png", "Figure 8 - Résumé généré et enregistré dans Odoo", 6.0),
          fig("10_vue_etudiant_resume.png", "Figure 9 - Consultation du résumé depuis un compte étudiant", 5.5),
          H2("4.2 Choix du modèle d'IA"),
          table([["Fournisseur", "Atouts", "Limites"],
                 ["Google Gemini 2.5 Flash (défaut)", "Offre gratuite, grand contexte, bon français, rapide", "Données envoyées à un tiers; quotas"],
                 ["Groq (Llama 3.3 70B)", "Très rapide, offre gratuite", "Contexte plus court; données envoyées à un tiers"],
                 ["OpenAI (GPT-4o mini)", "Qualité stable, faible coût", "Payant; données envoyées à un tiers"],
                 ["Ollama (Llama 3.2, local)", "Aucune donnée ne quitte l'école; gratuit", "Qualité et vitesse dépendantes du PC; modèle de petite taille"]], [4.5, 6, 5.5]),
          Spacer(1, 4), P("Nous avons rendu le fournisseur <b>configurable</b> plutôt que d'en imposer un : une école peut commencer avec Gemini puis passer à un modèle local si la confidentialité l'exige. Gemini 2.5 Flash est le choix par défaut pour son rapport qualité/coût/simplicité."),
          H2("4.3 Méthode de résumé"),
          P("Méthode en deux temps : (1) <b>extraction</b> du texte brut (pypdf pour les PDF, lecture du XML pour les DOCX, UTF-8 pour TXT/MD); (2) <b>synthèse</b> par le modèle avec un prompt imposant quatre rubriques : objectifs du cours, concepts clés et définitions, points à retenir pour le contrôle, limites éventuelles du résumé. La température est fixée à 0,2 pour limiter les inventions et le prompt interdit d'ajouter des informations absentes du support. Le texte est tronqué à 24 000 caractères (paramétrable). Les appels sont relancés automatiquement en cas d'erreur 429/5xx."),
          PageBreak()]

    # 5 migration
    S += [H1("5. Migration des données"),
          H2("5.1 Données de départ"),
          P("Sept fichiers Excel ont été constitués à partir de sources réelles de l'école (convocation MGSI, emplois du temps IL et MGSI S3, calendrier des contrôles IL) complétés par des données fictives marquées SIMULÉE (examens, notes). Ils comptent 35 lignes d'étudiants, 13 de professeurs, 18 de modules, 53 de séances, 17 de contrôles, 18 d'examens et 277 de notes (doublons et lignes invalides compris), avec des imperfections volontaires."),
          H2("5.2 Nettoyage"),
          table([["Fichier", "Lignes initiales", "Doublons", "Manquantes", "Formats", "Corrigées", "Rejetées", "Finales"],
                 ["etudiants", 35, 2, 9, 6, 7, 3, 32], ["professeurs", 13, 1, 0, 3, 3, 1, 12], ["modules_filieres", 18, 1, 1, 2, 3, 1, 17],
                 ["horaires", 53, 2, 2, 4, 5, 3, 50], ["calendrier_controles", 17, 1, 0, 5, 4, 1, 16], ["calendrier_examens", 18, 1, 1, 4, 5, 1, 17],
                 ["notes", 277, 3, 5, 2, 6, 5, 272], ["<b>Total</b>", "<b>431</b>", "<b>11</b>", "<b>18</b>", "<b>26</b>", "<b>33</b>", "<b>15</b>", "<b>416</b>"]], [3.6, 2.2, 1.8, 2.0, 1.7, 1.9, 1.7, 1.6]),
          Spacer(1, 4),
          fig("qualite_migration.png", "Figure 10 - Lignes corrigées et rejetées par fichier", 5.5, ARCH),
          P("Règles appliquées (scripts <i>clean_data.py</i> et <i>validate_data.py</i>) : suppression des doublons sur l'identifiant, normalisation des dates, heures, téléphones et casse, rejet des lignes dont la clé étrangère est invalide (ex. étudiant ETU999, professeur PROF999) ou dont l'identifiant est vide. Les motifs de rejet sont détaillés ligne par ligne dans <i>data/quality_reports/rapport_qualite_global.pdf</i>."),
          H2("5.3 Mapping Excel -> Odoo"),
          table([["Fichier Excel", "Modèle(s) Odoo", "Clé d'import", "Règles particulières"],
                 ["etudiants", "res.partner + ensiasd.student", "ID étudiant", "Statut d'affectation converti en liste de valeurs"],
                 ["professeurs", "res.partner + hr.employee + ensiasd.professor", "ID professeur", "Colonne Filière(s) -> relation plusieurs-à-plusieurs"],
                 ["modules_filieres", "ensiasd.module (+ ensiasd.filiere)", "ID module", "Professeur responsable obligatoire"],
                 ["horaires", "ensiasd.schedule", "ID horaire", "Clés professeur et module vérifiées"],
                 ["calendrier_controles / examens", "ensiasd.assessment + calendar.event", "ID contrôle / examen", "Responsable 'Non précisé' -> responsable du module; surveillant 'Non précisé' -> vide; heures locales UTC+1 converties en UTC"],
                 ["notes", "ensiasd.grade", "ID note", "Filière étudiant = filière module; note finale recalculée (40/60) et comparée à la source"]], [3.4, 4.6, 2.6, 5.4]),
          H2("5.4 Import et contrôle"),
          P("Le script <i>scripts/etl/import_to_odoo.py</i> importe dans l'ordre filières, professeurs, modules, étudiants, horaires, évaluations puis notes, via XML-RPC. Il est <b>idempotent</b> (recherche par clé métier : relancer ne crée pas de doublons) et écrit chaque ligne dans <i>import_log.csv</i> (créée, mise à jour, rejetée avec motif, contrôle). Une simulation complète en mémoire (<i>--dry-run</i>) a traité les 416 lignes nettoyées sans aucun rejet; l'import réel dans Odoo est à lancer par l'équipe et à documenter par la capture ci-dessous."),
          fig("12_import_log.png", "Figure 11 - Exécution de l'import et journal des lignes traitées", 4.5),
          fig("05_liste_etudiants.png", "Figure 12 - Étudiants importés dans Odoo", 5.0),
          PageBreak()]

    # 6 évaluation IA
    S += [H1("6. Évaluation du résumé par IA"),
          H2("6.1 Protocole"),
          P("Cinq supports de test (dossier <i>tests/sample_courses</i>) couvrent des formats et difficultés variés : ERP (TXT), Scrum (MD), bases de données avec sigles et formule (PDF), transformation digitale (DOCX) et un <b>PDF scanné sans couche texte</b> pour tester la limite de l'extraction. Pour chaque cours, une liste de notions clés attendues est définie à l'avance (<i>expected_keywords.json</i>). Le script <i>evaluate_summaries.py</i> mesure : couverture des notions clés, chiffres présents dans le résumé mais absents du cours (signal d'invention), taux de compression et durée. Une grille de notation manuelle (fidélité, complétude, clarté, utilité, de 1 à 5) complète ces mesures."),
          H2("6.2 Résultats")]
    labels = {"offline": "Baseline extractive (sans IA, point de comparaison)"}
    for prov, rows in res.items():
        ok = [r for r in rows if r["statut"] == "OK"]
        S.append(P(f"<b>{labels.get(prov, prov + ' - ' + (rows[0]['modele'] if rows else ''))}</b>"))
        S.append(table([["Cours", "Statut", "Source (car.)", "Résumé (car.)", "Compression", "Notions retrouvées", "Couverture", "Durée (s)"]] +
                       [[r["cours"], r["statut"] if r["statut"] == "OK" else "Erreur : texte non extrait", r["caracteres_source"], r["caracteres_resume"], (r["compression_%"] + " %") if r["compression_%"] else "-",
                         f"{r['notions_retrouvees']}/{r['notions_attendues']}" if r["notions_attendues"] else "-", (r["couverture_%"] + " %") if r["couverture_%"] else "-", r["duree_s"] or "-"] for r in rows],
                       [4.3, 2.0, 1.6, 1.6, 1.7, 1.7, 1.7, 1.4]))
        if ok:
            S.append(P(f"Couverture moyenne sur les {len(ok)} cours extraits : <b>{sum(float(r['couverture_%']) for r in ok) / len(ok):.0f} %</b>."))
    S.append(fig("evaluation_couverture.png", "Figure 13 - Couverture des notions clés", 5.5, ARCH))
    if set(res) == {"offline"}:
        S.append(P("<b>À compléter par l'équipe :</b> exécutez <i>python scripts/evaluate_summaries.py --provider gemini</i> (ou groq / ollama) puis relancez <i>build_report.py</i> : les résultats du modèle génératif apparaîtront ici avec la couverture, la durée et les chiffres inventés. Remplissez aussi <i>docs/evaluation/grille_notation_manuelle.xlsx</i> et reportez vos moyennes dans la conclusion de cette section."))
    S += [H2("6.3 Limites constatées et connues"),
          ] + B(["<b>PDF scannés</b> : mesuré, aucun texte n'est extrait (0 caractère). Le module le détecte et affiche un message clair, mais ne fait pas d'OCR. Piste : Tesseract.",
                 "<b>Formules, schémas, tableaux</b> : perdus ou aplatis par l'extraction; le prompt demande au modèle de le signaler.",
                 "<b>Documents longs</b> : au-delà de 24 000 caractères le texte est tronqué et la fin du cours n'est pas résumée (indiqué dans le prompt). Piste : résumer par blocs puis fusionner.",
                 "<b>Fiabilité</b> : un modèle génératif peut reformuler à tort ou inventer; le résumé est une aide à la révision, pas un substitut du cours. Le professeur peut relire avant de cocher <i>Visible aux étudiants</i>.",
                 "<b>Baseline extractive</b> : elle recopie des phrases du cours sans les reformuler et manque des notions réparties dans tout le texte (couverture limitée), ce qui justifie le recours à un modèle génératif.",
                 "<b>Dépendance externe</b> : quotas et indisponibilités des API; confidentialité des supports (réponse : Ollama local)."]) + [PageBreak()]

    # 7 tests
    status = CFG["recette_resultats"]
    T = [("T01", "Tests unitaires du service IA (extraction, prompts, 4 fournisseurs, relance 429, HTML échappé)", "9 tests passent", "python -m unittest scripts/tests/test_ai_utils_offline.py"),
         ("T02", "Import simulé des 7 fichiers nettoyés (--dry-run)", "416 lignes traitées, 0 rejet", "import_log_dryrun.csv"),
         ("T03", "Support PDF scanné", "Message clair, état Erreur, pas de plantage", "test_scanned_pdf_rejected_clearly"),
         ("T04", "Fichier non supporté ou vide", "Erreur explicite", "test_unsupported_and_empty"),
         ("T05", "Installer le module dans Odoo", "Installation sans erreur, menu visible", "Capture 04"),
         ("T06", "Import réel puis contrôle des effectifs", "32 étudiants, 12 professeurs, 17 modules, 272 notes", "Captures 05, 12"),
         ("T07", "Saisir CC=14 et examen=11 pour un étudiant", "Note finale 12,2 et résultat Validé", "Capture 06"),
         ("T08", "Note finale avec 11/20 et 10/20", "10,4 -> Non validé", "Capture 06"),
         ("T09", "Professeur dépose un support et génère le résumé", "Résumé enregistré, état Généré", "Captures 08, 09"),
         ("T10", "Étudiant consulte le résumé de sa filière", "Résumé lisible; bouton Générer absent", "Capture 10"),
         ("T11", "Étudiant tente de voir les notes d'un autre", "Aucune ligne visible / accès refusé", "Capture 11"),
         ("T12", "Étudiant d'une autre filière cherche le support", "Support invisible", "Capture 11")]
    S += [H1("7. Tests et recette"),
          P("Les scénarios T01 à T04 s'exécutent hors Odoo et ont été exécutés pendant la préparation du livrable. Les scénarios T05 à T12 se déroulent dans Odoo : leur résultat doit être renseigné par l'équipe dans <i>docs/report_config.json</i> (champ recette_resultats) puis le rapport regénéré. Le statut <b>À exécuter</b> signifie qu'ils n'ont pas encore été déroulés."),
          table([["ID", "Scénario", "Résultat attendu", "Preuve", "Résultat"]] + [[i, s, a, p, status.get(i, "À exécuter")] for i, s, a, p in T], [1.1, 6.2, 4.3, 2.8, 1.6]),
          Spacer(1, 6),
          fig("06_notes_validation.png", "Figure 14 - Calcul automatique de la note finale et du résultat", 5.0),
          fig("11_droits_etudiant_refus.png", "Figure 15 - Compte étudiant : données limitées à son profil", 5.0),
          fig("07_calendrier_evaluations.png", "Figure 16 - Contrôles et examens dans le Calendrier Odoo", 5.0),
          PageBreak()]

    # 8 déploiement
    S += [H1("8. Déploiement et conduite du changement"),
          H2("8.1 Plan de déploiement"),
          table([["Phase", "Actions", "Responsable"],
                 ["1. Préparation", "Sauvegarde PostgreSQL (pg_dump) et odoo.conf; installation du module sur la base de test", "Intégrateurs"],
                 ["2. Pilote", "Import des données d'une filière (MGSI), vérification par la scolarité, correction des rejets", "Scolarité + intégrateurs"],
                 ["3. Formation", "Sessions par profil (voir 8.2)", "Intégrateurs"],
                 ["4. Bascule", "Import complet, gel des fichiers Excel (lecture seule), ouverture des comptes", "Direction + scolarité"],
                 ["5. Suivi", "Support 4 semaines, collecte des retours, ajustements; archivage des Excel", "Intégrateurs"]], [3, 9.5, 3.5]),
          H2("8.2 Plan de formation"),
          table([["Public", "Durée", "Contenu"],
                 ["Administration / scolarité", "1 journée", "Navigation Odoo, création et correction des fiches, import, plannings, notes, paramètres IA, sauvegardes"],
                 ["Professeurs", "2 heures", "Consulter planning et surveillances, saisir des notes, déposer un support, générer et relire un résumé, publier"],
                 ["Étudiants", "30 minutes (ou tutoriel vidéo)", "Connexion, consultation des notes, du calendrier et des résumés; rappel des limites de l'IA"]], [4, 3.5, 8.5]),
          H2("8.3 Gestion des résistances"),
          table([["Résistance probable", "Cause", "Réponse"],
                 ["Habitude d'Excel (scolarité)", "Crainte de perdre le contrôle et de la charge de travail", "Associer la scolarité au pilote; montrer le gain (plus de ressaisie, calcul automatique des notes)"],
                 ["Méfiance envers l'IA (professeurs)", "Peur d'erreurs ou de remplacement", "Le professeur valide et publie; l'IA est un outil optionnel; limites expliquées"],
                 ["Inquiétude sur la confidentialité", "Supports envoyés à un service externe", "Option Ollama local; paramètres IA réservés à l'administration"],
                 ["Faible aisance numérique", "Interface nouvelle", "Formation courte, guides illustrés, référent par filière"],
                 ["Désintérêt des étudiants", "Pas d'incitation", "Résumés disponibles seulement dans Odoo; communication par la direction"]], [4, 4.5, 7.5]),
          H2("8.4 Risques et suites"),
          ] + B(["Intégrer l'OCR pour les PDF scannés et le résumé par blocs pour les longs cours.",
                 "Remplacer les données SIMULÉE (examens, notes) par les relevés officiels avant la production.",
                 "Planifier la sauvegarde automatique quotidienne de la base et tester la restauration.",
                 "Changer les mots de passe par défaut des comptes créés par l'import."]) + [
          H1("9. Répartition du travail et code source"),
          table([["Membre", "Tâches réalisées", "Part"]] + [[m["nom"], m["taches"], f"{m['pourcentage']} %"] for m in CFG["membres"]], [4.5, 10, 1.5]),
          Spacer(1, 6), P(f"Code source : <b>{CFG['lien_code_source']}</b>"),
          P("Contenu du dépôt : <i>custom_addons/ensiasd_academic_ai</i> (module), <i>scripts</i> (génération, nettoyage, validation, import, évaluation, tests), <i>data</i> (Excel bruts, nettoyés, rapports qualité), <i>tests/sample_courses</i> (supports de test), <i>docs</i> (rapport, schémas, évaluation)."),
          H1("10. Conclusion"),
          P("La solution remplace les sept fichiers Excel par un ERP Odoo cohérent : données migrées avec traçabilité, rôles et droits, calcul automatique des notes et service de résumé de cours par IA réellement intégré (bouton, enregistrement, consultation). Les principales limites sont la dépendance à la qualité de l'extraction de texte et du modèle choisi, et le caractère simulé d'une partie des données. La réussite du déploiement dépendra autant de la formation et de l'accompagnement des utilisateurs que de la technique.")]

    def footer(c, d):
        c.saveState(); c.setFont("Helvetica", 8); c.setFillColor(colors.grey)
        if d.page > 1:
            c.drawString(2 * cm, 1.2 * cm, "ENSIASD Taroudant - Projet ERP"); c.drawRightString(A4[0] - 2 * cm, 1.2 * cm, f"Page {d.page}")
        c.restoreState()
    OUT.parent.mkdir(parents=True, exist_ok=True)
    SimpleDocTemplate(str(OUT), pagesize=A4, leftMargin=2 * cm, rightMargin=2 * cm, topMargin=1.8 * cm, bottomMargin=1.8 * cm, title=CFG["titre"]).build(S, onFirstPage=footer, onLaterPages=footer)
    n = len(PdfReader(str(OUT)).pages)
    print(f"Rapport généré : {OUT} ({n} pages)" + ("  ATTENTION : plus de 25 pages !" if n > 25 else ""))


if __name__ == "__main__":
    build()
