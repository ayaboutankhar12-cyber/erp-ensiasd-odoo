# -*- coding: utf-8 -*-
"""Validation relationnelle et génération des rapports de qualité (Excel & PDF).

Vérifie les 14 fichiers Excel (data/raw_excel/ et data/cleaned/), contrôle
toutes les règles métier (32 étudiants, 12 professeurs, AZOUZI Hassan en IL,
17 modules, 50 horaires, 16 contrôles, 17 examens simulés, 272 notes avec seuil
12/20, intégrité des clés étrangères) et produit :
- data/quality_reports/rapport_qualite_global.xlsx
- data/quality_reports/rapport_qualite_global.pdf
"""

from __future__ import annotations

import sys
from pathlib import Path
from typing import Any

import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

SCRIPTS_DIR = Path(__file__).resolve().parent
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from clean_data import run_cleaning  # noqa: E402
from generate_data import (  # noqa: E402
    CLEANED_DIR,
    FILIERES,
    RAW_DIR,
    REPORT_DIR,
    SEUIL_VALIDATION,
    STUDENTS_REF,
)

EXPECTED_FILES = [
    "etudiants.xlsx",
    "professeurs.xlsx",
    "modules_filieres.xlsx",
    "horaires.xlsx",
    "calendrier_controles.xlsx",
    "calendrier_examens.xlsx",
    "notes.xlsx",
]

INCONSISTENCIES = [
    (
        "INC-01",
        "IL S3.pdf vs Calendrier contrôles IL",
        "Langue Française (M235_2 / IL)",
        "L'EDT IL mentionne Pr. Mohamed EL OUARDI alors que le calendrier des contrôles IL indique Pr. AZOUZI Hassan.",
        "Correction appliquée : AZOUZI Hassan (PROF012) retenu pour M235_2 (IL) ; Mohamed EL OUARDI (PROF003) maintenu uniquement sur MGSI (M231_1).",
    ),
    (
        "INC-02",
        "IL S3.pdf vs Calendrier contrôles IL",
        "M233_2 - Informatique quantique",
        "Module présent dans l'EDT IL (4 séances : CM, TD, TP G1, TP G2) mais absent du calendrier général des 8 contrôles IL.",
        "Documenté comme donnée manquante dans la source officielle des contrôles ; aucun contrôle inventé.",
    ),
    (
        "INC-03",
        "MGSI S3.pdf",
        "M235 - Audit des SI",
        "Deux créneaux le mercredi (14:30-16:15 et 16:30-18:15) sont libellés 'CM' sans séance 'TD', et chevauchent les TP G1/G2.",
        "Séances conservées telles qu'écrites dans le document officiel ; anomalie signalée pour révision pédagogique.",
    ),
    (
        "INC-04",
        "MGSI S3.pdf & IL S3.pdf",
        "Superpositions horaires intra-filière",
        "En MGSI (M234, M235, M233) et en IL (M233_1 & M233_2 en Salle 4 INFO / Salle 10), des séances se partagent un même créneau.",
        "Séances conservées séparément sans fusion ni suppression ; probable alternance hebdomadaire non précisée dans les PDF.",
    ),
    (
        "INC-05",
        "MGSI S3.pdf vs IL S3.pdf",
        "Conflit inter-filières (Pr. RASSAM LATIFA)",
        "Le jeudi 14:30-18:15, Pr. RASSAM LATIFA est planifiée simultanément en Salle 4 INFO pour MGSI (M232 TP) et IL (M231 TP).",
        "Conflit conservé à l'identique des EDT sources et signalé pour arbitrage lors du déploiement Odoo.",
    ),
    (
        "INC-06",
        "MGSI S3.pdf vs IL S3.pdf",
        "Séances CM mutualisées",
        "Trois CM sont communs MGSI + IL au même créneau/amphi : M232/M231 (Amphi 1), Transformation Digitale (Amphi 1), Langue Anglaise (Amphi 3).",
        "Modules gardés distincts par filière et par code officiel, tout en documentant la mutualisation d'amphithéâtre.",
    ),
    (
        "INC-07",
        "Sources contrôles MGSI vs IL",
        "Asymétrie des sources de contrôles",
        "MGSI provient d'une convocation individuelle (MOSSI IKRAME, sans professeurs) ; IL provient d'un calendrier général (sans code module).",
        "Source exacte conservée par ligne ; champs surveillants/responsables absents laissés non précisés.",
    ),
    (
        "INC-08",
        "Multi-sources (noms & intitulés)",
        "Variantes typographiques",
        "AIT MAIT HIND vs AIT-MAIT Hind ; Langue française vs Langues Française ; inversion Nom/Prénom entre étudiants.",
        "Identifiants stables attribués, noms complets des 32 étudiants conservés à l'identique de la liste officielle.",
    ),
]

OFFICIAL_VS_SIMULATED = [
    ("Filières & Période", "MGSI, IL ; 2026-2027 ; S3 ; Automne", "Officielle", "4 documents sources + cadrage"),
    ("Étudiants — Liste des 32 noms", "32 identités exactes (ETU001–ETU032)", "Officielle (liste fournie)", "Liste projet"),
    ("Étudiants — Affectation MGSI/IL (4)", "Mossi Ikrame, Boutankhar Aya (MGSI) ; Zemzmi Alaoui Inas, Aftati Wissal (IL)", "Confirmée / Officielle", "Convocation + validation"),
    ("Étudiants — Affectation (28) & Coordonnées", "Affectation des 28 autres étudiants + emails/téléphones", "Simulée (non officielle)", "Générée de façon équilibrée"),
    ("Professeurs (12)", "12 noms conservés + AZOUZI Hassan sur M235_2 (IL)", "Officielle (noms/affectations)", "EDT + Calendrier contrôles IL"),
    ("Professeurs — Coordonnées", "Emails et téléphones fictifs", "Simulée", "Générée pour Odoo"),
    ("Modules & Filières (17)", "8 modules MGSI + 9 modules IL avec codes officiels", "Officielle", "MGSI S3.pdf & IL S3.pdf"),
    ("Horaires d'enseignement (50)", "23 MGSI + 27 IL (hors correction AZOUZI Hassan sur M235_2)", "Officielle (corrigée M235_2)", "MGSI S3.pdf & IL S3.pdf"),
    ("Calendrier contrôles MGSI (8)", "Dates, heures, matières, local (convocation MOSSI IKRAME)", "Officielle (individuelle)", "Convocation_MGSI.pdf"),
    ("Calendrier contrôles IL (8)", "Dates, heures, modules, responsables, salles", "Officielle (générale)", "Calendrier_Controles_IL.png"),
    ("Calendrier examens (17)", "Dates janvier 2027, salles et surveillants", "SIMULÉE (100 %)", "Aucun calendrier officiel"),
    ("Notes des étudiants (272)", "CC (40 %) + Examen (60 %), seuil 12/20", "SIMULÉE (100 %)", "Aucun relevé officiel"),
]


def run_validations() -> tuple[dict[str, pd.DataFrame], list[dict[str, Any]], list[dict[str, Any]], dict[str, Any]]:
    """Valide l'existence, les volumes, les règles métier et les clés étrangères."""
    # 1. Lisibilité des 14 fichiers
    raw_dfs: dict[str, pd.DataFrame] = {}
    cleaned_dfs: dict[str, pd.DataFrame] = {}
    for fname in EXPECTED_FILES:
        raw_path = RAW_DIR / fname
        clean_path = CLEANED_DIR / fname
        if not raw_path.exists():
            raise FileNotFoundError(f"Fichier brut manquant: {raw_path}")
        if not clean_path.exists():
            raise FileNotFoundError(f"Fichier nettoyé manquant: {clean_path}")
        raw_dfs[fname] = pd.read_excel(raw_path)
        cleaned_dfs[fname] = pd.read_excel(clean_path)

    # Récupère les métriques réelles du pipeline de nettoyage
    _, cleaning_stats = run_cleaning(write_files=False)

    df_etu = cleaned_dfs["etudiants.xlsx"]
    df_prof = cleaned_dfs["professeurs.xlsx"]
    df_mod = cleaned_dfs["modules_filieres.xlsx"]
    df_hor = cleaned_dfs["horaires.xlsx"]
    df_cc = cleaned_dfs["calendrier_controles.xlsx"]
    df_ex = cleaned_dfs["calendrier_examens.xlsx"]
    df_note = cleaned_dfs["notes.xlsx"]

    checks: list[dict[str, Any]] = []

    def add_check(code: str, description: str, attendu: str, observe: str, ok: bool) -> None:
        checks.append({
            "Code contrôle": code,
            "Vérification": description,
            "Attendu": attendu,
            "Observé": observe,
            "Statut": "OK" if ok else "ÉCHEC",
        })

    # Contrôles volumétriques et métier
    add_check("CHK-01", "Nombre de fichiers Excel générés (raw + cleaned)", "14 fichiers", f"{len(raw_dfs) + len(cleaned_dfs)} fichiers", len(raw_dfs) == 7 and len(cleaned_dfs) == 7)

    etu_mgsi = int((df_etu["Code filière"] == "MGSI").sum())
    etu_il = int((df_etu["Code filière"] == "IL").sum())
    add_check("CHK-02", "Effectif étudiants et répartition équilibrée", "32 (16 MGSI / 16 IL)", f"{len(df_etu)} ({etu_mgsi} MGSI / {etu_il} IL)", len(df_etu) == 32 and etu_mgsi == 16 and etu_il == 16)

    expected_names = [row[1] for row in STUDENTS_REF]
    actual_names = df_etu["Nom complet"].tolist()
    add_check("CHK-03", "Conservation exacte des 32 noms complets", "32/32 identiques", f"{sum(a == b for a, b in zip(actual_names, expected_names))}/32 identiques", actual_names == expected_names)

    oblig_ok = (
        df_etu.loc[df_etu["Nom complet"] == "Mossi Ikrame", "Code filière"].iloc[0] == "MGSI"
        and df_etu.loc[df_etu["Nom complet"] == "Boutankhar Aya", "Code filière"].iloc[0] == "MGSI"
        and df_etu.loc[df_etu["Nom complet"] == "Zemzmi Alaoui Inas", "Code filière"].iloc[0] == "IL"
        and df_etu.loc[df_etu["Nom complet"] == "Aftati Wissal", "Code filière"].iloc[0] == "IL"
    )
    add_check("CHK-04", "Affectations obligatoires des 4 étudiantes", "2 MGSI + 2 IL conformes", "Conformes" if oblig_ok else "Non conformes", oblig_ok)

    prof_unique = df_prof["ID professeur"].nunique() == 12 and len(df_prof) == 12
    add_check("CHK-05", "Nombre et unicité des professeurs", "12 uniques", f"{len(df_prof)} lignes / {df_prof['ID professeur'].nunique()} uniques", prof_unique)

    mod_mgsi = int((df_mod["Code filière"] == "MGSI").sum())
    mod_il = int((df_mod["Code filière"] == "IL").sum())
    add_check("CHK-06", "Modules officiels par filière", "17 (8 MGSI / 9 IL)", f"{len(df_mod)} ({mod_mgsi} MGSI / {mod_il} IL)", len(df_mod) == 17 and mod_mgsi == 8 and mod_il == 9)

    azouzi_mod_ok = df_mod.loc[df_mod["ID module"] == "MOD015", "ID professeur responsable"].iloc[0] == "PROF012"
    azouzi_hor_ok = (df_hor.loc[df_hor["ID module"] == "MOD015", "ID professeur"] == "PROF012").all()
    azouzi_cc_ok = df_cc.loc[df_cc["ID module"] == "MOD015", "ID professeur responsable"].iloc[0] == "PROF012"
    elouardi_not_il = int(((df_hor["Filière"] == "IL") & (df_hor["ID professeur"] == "PROF003")).sum()) == 0
    add_check("CHK-07", "Correction AZOUZI Hassan (PROF012) sur M235_2 (IL)", "PROF012 partout en IL, PROF003 absent d'IL", f"mod={azouzi_mod_ok}, hor={azouzi_hor_ok}, cc={azouzi_cc_ok}, no_prof003_il={elouardi_not_il}", bool(azouzi_mod_ok and azouzi_hor_ok and azouzi_cc_ok and elouardi_not_il))

    hor_mgsi = int((df_hor["Filière"] == "MGSI").sum())
    hor_il = int((df_hor["Filière"] == "IL").sum())
    add_check("CHK-08", "Séances d'enseignement officielles", "50 (23 MGSI / 27 IL)", f"{len(df_hor)} ({hor_mgsi} MGSI / {hor_il} IL)", len(df_hor) == 50 and hor_mgsi == 23 and hor_il == 27)

    cc_mgsi = int((df_cc["Code filière"] == "MGSI").sum())
    cc_il = int((df_cc["Code filière"] == "IL").sum())
    add_check("CHK-09", "Contrôles continus officiels", "16 (8 MGSI / 8 IL)", f"{len(df_cc)} ({cc_mgsi} MGSI / {cc_il} IL)", len(df_cc) == 16 and cc_mgsi == 8 and cc_il == 8)

    ex_jan2027 = df_ex["Date"].astype(str).str.startswith("2027-01").all()
    ex_no_conflict = not df_ex.duplicated(subset=["Code filière", "Date", "Heure de début"]).any()
    ex_sim_flag = (df_ex["Statut des données"] == "SIMULÉE").all()
    add_check("CHK-10", "Examens simulés (janvier 2027, sans conflit par filière)", "17 examens SIMULÉE sans conflit", f"{len(df_ex)} examens, jan2027={ex_jan2027}, sans_conflit={ex_no_conflict}", len(df_ex) == 17 and bool(ex_jan2027 and ex_no_conflict and ex_sim_flag))

    # Vérification des 272 notes + formule 40/60 + seuil 12/20 + concordance filière
    calc_final = (df_note["Note contrôle /20"] * 0.40 + df_note["Note examen /20"] * 0.60).round(2)
    formula_ok = (df_note["Note finale /20"].round(2) == calc_final).all()
    expected_res = df_note["Note finale /20"].apply(lambda x: "Validé" if x >= SEUIL_VALIDATION else "Non validé / Rattrapage")
    threshold_ok = (df_note["Résultat"] == expected_res).all()
    add_check("CHK-11", "Notes simulées (272 lignes, formule 40/60, seuil 12/20)", "272 lignes, formule & seuil 12/20 exacts", f"{len(df_note)} lignes, formule={formula_ok}, seuil_12={threshold_ok}", len(df_note) == 272 and bool(formula_ok and threshold_ok))

    # Clés étrangères
    etu_ids = set(df_etu["ID étudiant"])
    prof_ids = set(df_prof["ID professeur"])
    mod_ids = set(df_mod["ID module"])
    etu_fil_map = dict(zip(df_etu["ID étudiant"], df_etu["Code filière"]))
    mod_fil_map = dict(zip(df_mod["ID module"], df_mod["Code filière"]))

    fk_ok = (
        set(df_etu["Code filière"]).issubset(FILIERES.keys())
        and set(df_mod["Code filière"]).issubset(FILIERES.keys())
        and set(df_mod["ID professeur responsable"]).issubset(prof_ids)
        and set(df_hor["ID professeur"]).issubset(prof_ids)
        and set(df_hor["ID module"]).issubset(mod_ids)
        and set(df_cc["ID module"]).issubset(mod_ids)
        and set(df_ex["ID module"]).issubset(mod_ids)
        and set(df_ex["ID professeur surveillant"]).issubset(prof_ids)
        and set(df_note["ID étudiant"]).issubset(etu_ids)
        and set(df_note["ID module"]).issubset(mod_ids)
        and all(etu_fil_map[r["ID étudiant"]] == mod_fil_map[r["ID module"]] == r["Code filière"] for _, r in df_note.iterrows())
    )
    add_check("CHK-12", "Intégrité référentielle complète entre les 7 fichiers", "100 % des FK valides + concordance filières", "100 % valide" if fk_ok else "Erreur FK détectée", fk_ok)

    # Statistiques notes
    valides = int((df_note["Résultat"] == "Validé").sum())
    rattrap = int((df_note["Résultat"] == "Non validé / Rattrapage").sum())
    notes_summary = {
        "total_notes": len(df_note),
        "valides": valides,
        "rattrapage": rattrap,
        "taux_reussite": round(valides * 100.0 / len(df_note), 2),
        "moyenne_generale": round(float(df_note["Note finale /20"].mean()), 2),
        "moyenne_mgsi": round(float(df_note.loc[df_note["Code filière"] == "MGSI", "Note finale /20"].mean()), 2),
        "moyenne_il": round(float(df_note.loc[df_note["Code filière"] == "IL", "Note finale /20"].mean()), 2),
    }

    if any(c["Statut"] != "OK" for c in checks):
        failed = [c for c in checks if c["Statut"] != "OK"]
        raise AssertionError(f"Échec de validation: {failed}")

    return cleaned_dfs, cleaning_stats, checks, notes_summary


def generate_excel_report(
    cleaning_stats: list[dict[str, Any]],
    checks: list[dict[str, Any]],
    notes_summary: dict[str, Any],
) -> Path:
    """Crée data/quality_reports/rapport_qualite_global.xlsx."""
    REPORT_DIR.mkdir(parents=True, exist_ok=True)
    out_path = REPORT_DIR / "rapport_qualite_global.xlsx"

    df_stats = pd.DataFrame([
        {
            "Fichier": s["fichier"],
            "Lignes initiales": s["lignes_initiales"],
            "Doublons détectés": s["doublons_detectes"],
            "Valeurs manquantes": s["valeurs_manquantes"],
            "Erreurs de format": s["erreurs_format"],
            "Lignes corrigées": s["lignes_corrigees"],
            "Lignes rejetées": s["lignes_rejetees"],
            "Lignes finales": s["lignes_finales"],
            "Détails des rejets": s["details_rejets"],
        }
        for s in cleaning_stats
    ])
    totals = {
        "Fichier": "TOTAL GLOBAL",
        "Lignes initiales": int(df_stats["Lignes initiales"].sum()),
        "Doublons détectés": int(df_stats["Doublons détectés"].sum()),
        "Valeurs manquantes": int(df_stats["Valeurs manquantes"].sum()),
        "Erreurs de format": int(df_stats["Erreurs de format"].sum()),
        "Lignes corrigées": int(df_stats["Lignes corrigées"].sum()),
        "Lignes rejetées": int(df_stats["Lignes rejetées"].sum()),
        "Lignes finales": int(df_stats["Lignes finales"].sum()),
        "Détails des rejets": "Synthèse cumulée des 7 fichiers",
    }
    df_stats = pd.concat([df_stats, pd.DataFrame([totals])], ignore_index=True)

    df_checks = pd.DataFrame(checks)
    df_inc = pd.DataFrame(INCONSISTENCIES, columns=["Code", "Source(s)", "Élément", "Incohérence détectée", "Traitement appliqué"])
    df_off = pd.DataFrame(OFFICIAL_VS_SIMULATED, columns=["Domaine", "Contenu", "Classification", "Origine"])
    df_notes_kpi = pd.DataFrame([
        {"Indicateur": "Seuil de validation appliqué", "Valeur": f"{SEUIL_VALIDATION:.2f} / 20"},
        {"Indicateur": "Pondération appliquée", "Valeur": "40 % Contrôle continu + 60 % Examen final"},
        {"Indicateur": "Nombre total de notes simulées", "Valeur": notes_summary["total_notes"]},
        {"Indicateur": "Modules validés (>= 12/20)", "Valeur": f"{notes_summary['valides']} ({notes_summary['taux_reussite']} %)"},
        {"Indicateur": "Non validés / Rattrapage (< 12/20)", "Valeur": notes_summary["rattrapage"]},
        {"Indicateur": "Moyenne générale simulée", "Valeur": f"{notes_summary['moyenne_generale']} / 20"},
        {"Indicateur": "Moyenne MGSI simulée", "Valeur": f"{notes_summary['moyenne_mgsi']} / 20"},
        {"Indicateur": "Moyenne IL simulée", "Valeur": f"{notes_summary['moyenne_il']} / 20"},
    ])

    sheets = {
        "Synthèse_Nettoyage": df_stats,
        "Intégrité_Relations": df_checks,
        "Incohérences_Sources": df_inc,
        "Officiel_vs_Simulé": df_off,
        "Stats_Notes_12_20": df_notes_kpi,
    }

    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
        header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        total_fill = PatternFill(start_color="D9E2F3", end_color="D9E2F3", fill_type="solid")
        ok_fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")

        for sheet_name, df in sheets.items():
            df.to_excel(writer, index=False, sheet_name=sheet_name)
            ws = writer.sheets[sheet_name]
            ws.auto_filter.ref = f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"
            ws.freeze_panes = "A2"

            for c_idx in range(1, ws.max_column + 1):
                cell = ws.cell(row=1, column=c_idx)
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            ws.row_dimensions[1].height = 26

            for r_idx in range(2, ws.max_row + 1):
                for c_idx in range(1, ws.max_column + 1):
                    cell = ws.cell(row=r_idx, column=c_idx)
                    cell.alignment = Alignment(vertical="center", wrap_text=True)
                    if sheet_name == "Synthèse_Nettoyage" and r_idx == ws.max_row:
                        cell.fill = total_fill
                        cell.font = Font(name="Calibri", size=10, bold=True)
                    elif sheet_name == "Intégrité_Relations" and c_idx == ws.max_column and cell.value == "OK":
                        cell.fill = ok_fill
                        cell.font = Font(name="Calibri", size=10, bold=True)

            for c_idx in range(1, ws.max_column + 1):
                col_letter = get_column_letter(c_idx)
                max_len = max(len(str(ws.cell(row=r, column=c_idx).value or "")) for r in range(1, ws.max_row + 1))
                ws.column_dimensions[col_letter].width = min(max(max_len + 3, 14), 52)

    return out_path


def generate_pdf_report(
    cleaning_stats: list[dict[str, Any]],
    checks: list[dict[str, Any]],
    notes_summary: dict[str, Any],
) -> Path:
    """Crée data/quality_reports/rapport_qualite_global.pdf."""
    REPORT_DIR.mkdir(parents=True, exist_ok=True)
    out_path = REPORT_DIR / "rapport_qualite_global.pdf"

    doc = SimpleDocTemplate(
        str(out_path),
        pagesize=landscape(A4),
        leftMargin=1.2 * cm,
        rightMargin=1.2 * cm,
        topMargin=1.2 * cm,
        bottomMargin=1.2 * cm,
    )
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle("TitleCustom", parent=styles["Title"], fontSize=16, textColor=colors.HexColor("#1F4E78"), spaceAfter=6)
    h2_style = ParagraphStyle("H2Custom", parent=styles["Heading2"], fontSize=12, textColor=colors.HexColor("#1F4E78"), spaceBefore=10, spaceAfter=5)
    cell_style = ParagraphStyle("CellCustom", parent=styles["Normal"], fontSize=8, leading=10)
    cell_bold = ParagraphStyle("CellBold", parent=cell_style, fontName="Helvetica-Bold")
    meta_style = ParagraphStyle("MetaCustom", parent=styles["Normal"], fontSize=9.5, leading=13, spaceAfter=6)

    elements: list[Any] = [
        Paragraph("RAPPORT GLOBAL DE QUALITÉ ET DE PRÉPARATION DES DONNÉES — PROJET ERP ENSIASD TAROUDANT", title_style),
        Paragraph(
            "Année universitaire : <b>2026-2027</b> | Semestre : <b>S3</b> | Session : <b>Automne</b> | "
            "Filières : <b>MGSI</b> &amp; <b>IL</b> | Seuil de validation : <b>12,00 / 20</b> (40 % CC + 60 % Examen)",
            meta_style,
        ),
        Spacer(1, 4),
    ]

    def _styled_table(data: list[list[Any]], col_widths: list[float]) -> Table:
        tbl = Table(data, colWidths=col_widths, repeatRows=1)
        tbl.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1F4E78")),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("FONTSIZE", (0, 0), (-1, 0), 8.5),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#BFBFBF")),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F5F8FC")]),
            ("TOPPADDING", (0, 0), (-1, -1), 4),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ]))
        return tbl

    # Section 1 : Métriques de nettoyage
    elements.append(Paragraph("1. Bilan du Data Cleaning (data/raw_excel/ -> data/cleaned/)", h2_style))
    t1_data = [[
        "Fichier", "Init.", "Doublons", "Manq.",
        "Format", "Corrigées", "Rejetées", "Finales", "Motifs des rejets",
    ]]
    totals = [0, 0, 0, 0, 0, 0, 0]
    for s in cleaning_stats:
        vals = [
            s["lignes_initiales"], s["doublons_detectes"], s["valeurs_manquantes"],
            s["erreurs_format"], s["lignes_corrigees"], s["lignes_rejetees"], s["lignes_finales"],
        ]
        totals = [a + b for a, b in zip(totals, vals)]
        t1_data.append([
            Paragraph(s["fichier"], cell_bold),
            *[str(v) for v in vals],
            Paragraph(s["details_rejets"], cell_style),
        ])
    t1_data.append([Paragraph("TOTAL GLOBAL", cell_bold), *[str(v) for v in totals], Paragraph("Cumul des 7 fichiers", cell_style)])
    t1 = _styled_table(t1_data, [4.3 * cm, 1.4 * cm, 1.8 * cm, 1.5 * cm, 1.6 * cm, 1.9 * cm, 1.8 * cm, 1.6 * cm, 11.4 * cm])
    t1.setStyle(TableStyle([("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#D9E2F3")), ("FONTNAME", (0, -1), (-1, -1), "Helvetica-Bold")]))
    elements.extend([t1, Spacer(1, 8)])

    # Section 2 : Vérifications d'intégrité et règles métier
    elements.append(Paragraph("2. Vérification de l'intégrité relationnelle et des règles métier", h2_style))
    t2_data = [["Code", "Vérification", "Attendu", "Observé", "Statut"]]
    for c in checks:
        t2_data.append([
            c["Code contrôle"],
            Paragraph(c["Vérification"], cell_style),
            Paragraph(c["Attendu"], cell_style),
            Paragraph(c["Observé"], cell_style),
            Paragraph(f"<b>{c['Statut']}</b>", cell_style),
        ])
    elements.extend([_styled_table(t2_data, [1.8 * cm, 8.2 * cm, 6.5 * cm, 8.8 * cm, 2.0 * cm]), Spacer(1, 8)])

    # Section 3 : Notes & seuil 12/20
    elements.append(Paragraph("3. Synthèse des notes simulées (Seuil officiel de validation = 12,00 / 20)", h2_style))
    elements.append(Paragraph(
        f"Sur <b>{notes_summary['total_notes']}</b> notes simulées (16 MGSI × 8 modules + 16 IL × 9 modules), "
        f"<b>{notes_summary['valides']}</b> modules sont validés (&ge; 12/20, soit <b>{notes_summary['taux_reussite']} %</b>) "
        f"et <b>{notes_summary['rattrapage']}</b> sont en non validé / rattrapage (&lt; 12/20). "
        f"Moyenne générale simulée : <b>{notes_summary['moyenne_generale']}/20</b> "
        f"(MGSI : <b>{notes_summary['moyenne_mgsi']}/20</b>, IL : <b>{notes_summary['moyenne_il']}/20</b>).",
        meta_style,
    ))

    # Section 4 : Incohérences sources
    elements.append(Paragraph("4. Incohérences détectées entre les documents sources et traitements appliqués", h2_style))
    t4_data = [["Code", "Source(s)", "Élément", "Incohérence détectée", "Traitement / Décision"]]
    for code, src, elem, desc, fix in INCONSISTENCIES:
        t4_data.append([code, Paragraph(src, cell_style), Paragraph(elem, cell_bold), Paragraph(desc, cell_style), Paragraph(fix, cell_style)])
    elements.extend([_styled_table(t4_data, [1.6 * cm, 4.4 * cm, 4.5 * cm, 8.4 * cm, 8.4 * cm]), Spacer(1, 8)])

    # Section 5 : Officiel vs Simulé
    elements.append(Paragraph("5. Distinction entre données officielles et données simulées", h2_style))
    t5_data = [["Domaine", "Contenu", "Statut", "Origine"]]
    for dom, cont, stat, orig in OFFICIAL_VS_SIMULATED:
        t5_data.append([Paragraph(dom, cell_bold), Paragraph(cont, cell_style), Paragraph(stat, cell_style), Paragraph(orig, cell_style)])
    elements.append(_styled_table(t5_data, [5.2 * cm, 11.2 * cm, 4.7 * cm, 6.2 * cm]))

    doc.build(elements)
    return out_path


def main() -> None:
    cleaned_dfs, cleaning_stats, checks, notes_summary = run_validations()
    xlsx_report = generate_excel_report(cleaning_stats, checks, notes_summary)
    pdf_report = generate_pdf_report(cleaning_stats, checks, notes_summary)

    print("=== VALIDATION COMPLÈTE RÉUSSIE ===")
    for c in checks:
        print(f"[{c['Statut']}] {c['Code contrôle']} - {c['Vérification']} -> {c['Observé']}")
    print(f"[REPORT XLSX] {xlsx_report}")
    print(f"[REPORT PDF]  {pdf_report}")


if __name__ == "__main__":
    main()
