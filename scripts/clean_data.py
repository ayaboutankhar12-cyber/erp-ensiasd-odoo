# -*- coding: utf-8 -*-
"""Pipeline de nettoyage (Data Cleaning) des 7 fichiers Excel bruts vers data/cleaned/.

Lit les fichiers dans data/raw_excel/, détecte et journalise :
- doublons exacts ou sur clé primaire,
- valeurs manquantes (récupérables vs irrécupérables),
- erreurs de format (espaces, casse, dates, heures, téléphones, décimales),
- incohérences de calcul ou de référentiel,
puis exporte les 7 fichiers propres dans data/cleaned/.
"""

from __future__ import annotations

import re
import sys
from pathlib import Path
from typing import Any

import pandas as pd

SCRIPTS_DIR = Path(__file__).resolve().parent
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from generate_data import (  # noqa: E402
    ANNEE_UNIVERSITAIRE,
    CLEANED_DIR,
    FILIERES,
    PROFESSORS_REF,
    RAW_DIR,
    SEMESTRE,
    SEUIL_VALIDATION,
    STUDENTS_REF,
    save_formatted_excel,
)

CANONICAL_STUDENT_NAMES = {row[0]: row[1] for row in STUDENTS_REF}
CANONICAL_PROF_NAMES = {row[0]: row[1] for row in PROFESSORS_REF}


def _clean_str(val: Any) -> str | None:
    if pd.isna(val):
        return None
    s = re.sub(r"\s+", " ", str(val)).strip()
    return s if s else None


def _norm_phone(val: Any, idx_fallback: int = 0) -> tuple[str, bool]:
    s = _clean_str(val)
    if not s:
        return f"+212 600 00 00 {idx_fallback:02d}", True
    digits = re.sub(r"\D", "", s)
    if digits.startswith("0") and len(digits) == 10:
        digits = "212" + digits[1:]
    if digits.startswith("212") and len(digits) == 12:
        formatted = f"+212 {digits[3:6]} {digits[6:8]} {digits[8:10]} {digits[10:12]}"
        return formatted, (formatted != str(val))
    return s, (s != str(val))


def _norm_date(val: Any) -> tuple[str | None, bool]:
    s = _clean_str(val)
    if not s:
        return None, False
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%Y/%m/%d"):
        try:
            dt_val = pd.to_datetime(s, format=fmt)
            iso = dt_val.strftime("%Y-%m-%d")
            return iso, (iso != str(val).strip())
        except ValueError:
            continue
    parsed = pd.to_datetime(s, errors="coerce", dayfirst=True)
    if pd.isna(parsed):
        return None, True
    iso = parsed.strftime("%Y-%m-%d")
    return iso, (iso != str(val).strip())


def _norm_time(val: Any) -> tuple[str | None, bool]:
    s = _clean_str(val)
    if not s:
        return None, False
    norm = s.lower().replace("h", ":")
    m = re.match(r"^(\d{1,2}):(\d{2})$", norm)
    if not m:
        return None, True
    out = f"{int(m.group(1)):02d}:{int(m.group(2)):02d}"
    return out, (out != str(val).strip())


def _norm_float(val: Any) -> tuple[float | None, bool]:
    if pd.isna(val):
        return None, False
    if isinstance(val, (int, float)):
        return round(float(val), 2), False
    s = _clean_str(val)
    if not s:
        return None, False
    had_comma = "," in s
    s_dot = s.replace(",", ".")
    try:
        return round(float(s_dot), 2), had_comma or (s != str(val))
    except ValueError:
        return None, True


def clean_etudiants(df_raw: pd.DataFrame) -> tuple[pd.DataFrame, dict[str, Any]]:
    initial_rows = len(df_raw)
    missing_count = int(df_raw.isna().sum().sum())
    dup_mask = df_raw.duplicated(subset=["ID étudiant"], keep="first") & df_raw["ID étudiant"].notna()
    duplicates = int(dup_mask.sum())

    format_errors = 0
    corrected_rows = 0
    rejected_reasons: list[str] = []
    clean_rows = []
    seen_ids: set[str] = set()

    for idx, row in df_raw.iterrows():
        eid = _clean_str(row["ID étudiant"])
        fil = _clean_str(row["Code filière"])
        if not eid or not fil or fil.upper() not in FILIERES:
            rejected_reasons.append(f"Ligne {idx + 2}: ID ou Code filière invalide ({eid}, {fil})")
            continue
        if eid in seen_ids:
            rejected_reasons.append(f"Ligne {idx + 2}: Doublon ID étudiant {eid}")
            continue
        seen_ids.add(eid)

        row_modified = False
        fil_code = fil.upper()
        if str(row["Code filière"]) != fil_code:
            format_errors += 1
            row_modified = True

        full_name = _clean_str(row["Nom complet"])
        canonical = CANONICAL_STUDENT_NAMES.get(eid, full_name)
        if str(row["Nom complet"]) != canonical:
            format_errors += 1
            row_modified = True

        email = _clean_str(row["Email"])
        email_norm = email.lower() if email else f"{eid.lower()}@ensiasd-etu.ma"
        if str(row["Email"]) != email_norm:
            format_errors += 1
            row_modified = True

        phone_norm, phone_changed = _norm_phone(row["Téléphone"], idx + 1)
        if phone_changed:
            format_errors += 1
            row_modified = True

        nom_fil = _clean_str(row["Nom de la filière"])
        if nom_fil != FILIERES[fil_code]:
            row_modified = True

        annee = _clean_str(row["Année universitaire"])
        if annee != ANNEE_UNIVERSITAIRE:
            row_modified = True

        sem = _clean_str(row["Semestre"])
        sem_norm = sem.upper() if sem else SEMESTRE
        if str(row["Semestre"]) != sem_norm:
            if sem is not None:
                format_errors += 1
            row_modified = True

        if row_modified:
            corrected_rows += 1

        clean_rows.append({
            "ID étudiant": eid,
            "Nom complet": canonical,
            "Nom": _clean_str(row["Nom"]),
            "Prénom": _clean_str(row["Prénom"]),
            "Email": email_norm,
            "Téléphone": phone_norm,
            "Code filière": fil_code,
            "Nom de la filière": FILIERES[fil_code],
            "Année universitaire": ANNEE_UNIVERSITAIRE,
            "Semestre": sem_norm,
            "Statut affectation": _clean_str(row["Statut affectation"]),
        })

    df_clean = pd.DataFrame(clean_rows)
    stats = {
        "fichier": "etudiants.xlsx",
        "lignes_initiales": initial_rows,
        "doublons_detectes": duplicates,
        "valeurs_manquantes": missing_count,
        "erreurs_format": format_errors,
        "lignes_corrigees": corrected_rows,
        "lignes_rejetees": len(rejected_reasons),
        "lignes_finales": len(df_clean),
        "details_rejets": "; ".join(rejected_reasons) if rejected_reasons else "Aucun",
    }
    return df_clean, stats


def clean_professeurs(df_raw: pd.DataFrame) -> tuple[pd.DataFrame, dict[str, Any]]:
    initial_rows = len(df_raw)
    missing_count = int(df_raw.isna().sum().sum())
    dup_mask = df_raw.duplicated(subset=["ID professeur"], keep="first") & df_raw["ID professeur"].notna()
    duplicates = int(dup_mask.sum())

    format_errors = 0
    corrected_rows = 0
    rejected_reasons: list[str] = []
    clean_rows = []
    seen_ids: set[str] = set()

    for idx, row in df_raw.iterrows():
        pid = _clean_str(row["ID professeur"])
        if not pid:
            rejected_reasons.append(f"Ligne {idx + 2}: ID professeur manquant")
            continue
        if pid in seen_ids:
            rejected_reasons.append(f"Ligne {idx + 2}: Doublon ID professeur {pid}")
            continue
        seen_ids.add(pid)

        row_modified = False
        email = _clean_str(row["Email fictif"])
        email_norm = email.lower() if email else f"{pid.lower()}@ensiasd-prof.ma"
        if str(row["Email fictif"]) != email_norm:
            format_errors += 1
            row_modified = True

        phone_norm, phone_changed = _norm_phone(row["Téléphone fictif"], idx + 1)
        if phone_changed:
            format_errors += 1
            row_modified = True

        fils_raw = _clean_str(row["Filière(s)"]) or ""
        fils_norm = ", ".join(p.strip().upper() for p in fils_raw.split(",") if p.strip())
        if str(row["Filière(s)"]) != fils_norm:
            format_errors += 1
            row_modified = True

        if row_modified:
            corrected_rows += 1

        clean_rows.append({
            "ID professeur": pid,
            "Nom complet": CANONICAL_PROF_NAMES.get(pid, _clean_str(row["Nom complet"])),
            "Nom": _clean_str(row["Nom"]),
            "Prénom": _clean_str(row["Prénom"]),
            "Email fictif": email_norm,
            "Téléphone fictif": phone_norm,
            "Modules enseignés": _clean_str(row["Modules enseignés"]),
            "Filière(s)": fils_norm,
        })

    df_clean = pd.DataFrame(clean_rows)
    stats = {
        "fichier": "professeurs.xlsx",
        "lignes_initiales": initial_rows,
        "doublons_detectes": duplicates,
        "valeurs_manquantes": missing_count,
        "erreurs_format": format_errors,
        "lignes_corrigees": corrected_rows,
        "lignes_rejetees": len(rejected_reasons),
        "lignes_finales": len(df_clean),
        "details_rejets": "; ".join(rejected_reasons) if rejected_reasons else "Aucun",
    }
    return df_clean, stats


def clean_modules(df_raw: pd.DataFrame, valid_profs: set[str]) -> tuple[pd.DataFrame, dict[str, Any]]:
    initial_rows = len(df_raw)
    missing_count = int(df_raw.isna().sum().sum())
    dup_mask = df_raw.duplicated(subset=["ID module"], keep="first") & df_raw["ID module"].notna()
    duplicates = int(dup_mask.sum())

    format_errors = 0
    corrected_rows = 0
    rejected_reasons: list[str] = []
    clean_rows = []
    seen_ids: set[str] = set()

    for idx, row in df_raw.iterrows():
        mid = _clean_str(row["ID module"])
        pid = _clean_str(row["ID professeur responsable"])
        fil = _clean_str(row["Code filière"])
        if not mid or not fil or fil.upper() not in FILIERES or pid not in valid_profs:
            rejected_reasons.append(f"Ligne {idx + 2}: Module ou clé étrangère invalide ({mid}, {pid}, {fil})")
            continue
        if mid in seen_ids:
            rejected_reasons.append(f"Ligne {idx + 2}: Doublon ID module {mid}")
            continue
        seen_ids.add(mid)

        row_modified = False
        fil_code = fil.upper()
        if str(row["Code filière"]) != fil_code:
            format_errors += 1
            row_modified = True

        prof_canonical = CANONICAL_PROF_NAMES[pid]
        if str(row["Nom du professeur"]) != prof_canonical:
            format_errors += 1
            row_modified = True

        if _clean_str(row["Nom de la filière"]) != FILIERES[fil_code]:
            row_modified = True

        if row_modified:
            corrected_rows += 1

        clean_rows.append({
            "ID module": mid,
            "Code module": _clean_str(row["Code module"]),
            "Nom du module": _clean_str(row["Nom du module"]),
            "Code filière": fil_code,
            "Nom de la filière": FILIERES[fil_code],
            "ID professeur responsable": pid,
            "Nom du professeur": prof_canonical,
        })

    df_clean = pd.DataFrame(clean_rows)
    stats = {
        "fichier": "modules_filieres.xlsx",
        "lignes_initiales": initial_rows,
        "doublons_detectes": duplicates,
        "valeurs_manquantes": missing_count,
        "erreurs_format": format_errors,
        "lignes_corrigees": corrected_rows,
        "lignes_rejetees": len(rejected_reasons),
        "lignes_finales": len(df_clean),
        "details_rejets": "; ".join(rejected_reasons) if rejected_reasons else "Aucun",
    }
    return df_clean, stats


def clean_horaires(
    df_raw: pd.DataFrame, valid_profs: set[str], valid_mods: set[str]
) -> tuple[pd.DataFrame, dict[str, Any]]:
    initial_rows = len(df_raw)
    missing_count = int(df_raw.isna().sum().sum())
    dup_mask = df_raw.duplicated(subset=["ID horaire"], keep="first") & df_raw["ID horaire"].notna()
    duplicates = int(dup_mask.sum())

    format_errors = 0
    corrected_rows = 0
    rejected_reasons: list[str] = []
    clean_rows = []
    seen_ids: set[str] = set()

    for idx, row in df_raw.iterrows():
        hid = _clean_str(row["ID horaire"])
        pid = _clean_str(row["ID professeur"])
        mid = _clean_str(row["ID module"])
        fil = _clean_str(row["Filière"])
        if not hid or pid not in valid_profs or mid not in valid_mods or not fil or fil.upper() not in FILIERES:
            rejected_reasons.append(f"Ligne {idx + 2}: Clé étrangère invalide ({hid}, {pid}, {mid})")
            continue
        if hid in seen_ids:
            rejected_reasons.append(f"Ligne {idx + 2}: Doublon ID horaire {hid}")
            continue
        seen_ids.add(hid)

        row_modified = False
        jour_raw = _clean_str(row["Jour"]) or ""
        jour_norm = jour_raw.capitalize()
        if str(row["Jour"]) != jour_norm:
            format_errors += 1
            row_modified = True

        t_seance_raw = _clean_str(row["Type de séance"]) or ""
        t_seance = t_seance_raw.upper()
        if str(row["Type de séance"]) != t_seance:
            format_errors += 1
            row_modified = True

        grp_raw = _clean_str(row["Groupe"]) or "Tous"
        grp_norm = "Tous" if grp_raw.lower() == "tous" else grp_raw.upper()
        if str(row["Groupe"]) != grp_norm:
            format_errors += 1
            row_modified = True

        h_deb, c1 = _norm_time(row["Heure de début"])
        h_fin, c2 = _norm_time(row["Heure de fin"])
        if c1 or c2:
            format_errors += 1
            row_modified = True

        if _clean_str(row["Année universitaire"]) != ANNEE_UNIVERSITAIRE:
            row_modified = True

        if row_modified:
            corrected_rows += 1

        clean_rows.append({
            "ID horaire": hid,
            "ID professeur": pid,
            "ID module": mid,
            "Filière": fil.upper(),
            "Jour": jour_norm,
            "Heure de début": h_deb,
            "Heure de fin": h_fin,
            "Type de séance": t_seance,
            "Groupe": grp_norm,
            "Salle": _clean_str(row["Salle"]),
            "Année universitaire": ANNEE_UNIVERSITAIRE,
            "Semestre": SEMESTRE,
        })

    df_clean = pd.DataFrame(clean_rows)
    stats = {
        "fichier": "horaires.xlsx",
        "lignes_initiales": initial_rows,
        "doublons_detectes": duplicates,
        "valeurs_manquantes": missing_count,
        "erreurs_format": format_errors,
        "lignes_corrigees": corrected_rows,
        "lignes_rejetees": len(rejected_reasons),
        "lignes_finales": len(df_clean),
        "details_rejets": "; ".join(rejected_reasons) if rejected_reasons else "Aucun",
    }
    return df_clean, stats


def clean_controles(df_raw: pd.DataFrame, valid_mods: set[str]) -> tuple[pd.DataFrame, dict[str, Any]]:
    initial_rows = len(df_raw)
    missing_count = int(df_raw.isna().sum().sum())
    dup_mask = df_raw.duplicated(subset=["ID contrôle"], keep="first") & df_raw["ID contrôle"].notna()
    duplicates = int(dup_mask.sum())

    format_errors = 0
    corrected_rows = 0
    rejected_reasons: list[str] = []
    clean_rows = []
    seen_ids: set[str] = set()

    for idx, row in df_raw.iterrows():
        cid = _clean_str(row["ID contrôle"])
        mid = _clean_str(row["ID module"])
        fil = _clean_str(row["Code filière"])
        if not cid or mid not in valid_mods or not fil or fil.upper() not in FILIERES:
            rejected_reasons.append(f"Ligne {idx + 2}: Contrôle invalide ({cid}, {mid})")
            continue
        if cid in seen_ids:
            rejected_reasons.append(f"Ligne {idx + 2}: Doublon ID contrôle {cid}")
            continue
        seen_ids.add(cid)

        row_modified = False
        fil_code = fil.upper()
        if str(row["Code filière"]) != fil_code:
            format_errors += 1
            row_modified = True

        date_iso, d_changed = _norm_date(row["Date"])
        if d_changed or date_iso is None:
            format_errors += 1
            row_modified = True

        h_deb, c1 = _norm_time(row["Heure de début"])
        h_fin, c2 = _norm_time(row["Heure de fin"])
        if c1 or c2:
            format_errors += 1
            row_modified = True

        if row_modified:
            corrected_rows += 1

        clean_rows.append({
            "ID contrôle": cid,
            "Code filière": fil_code,
            "ID module": mid,
            "Code module": _clean_str(row["Code module"]),
            "Nom du module": _clean_str(row["Nom du module"]),
            "Date": date_iso,
            "Heure de début": h_deb,
            "Heure de fin": h_fin,
            "Salle": _clean_str(row["Salle"]),
            "ID professeur responsable": _clean_str(row["ID professeur responsable"]),
            "Professeur responsable": _clean_str(row["Professeur responsable"]),
            "ID professeur surveillant": _clean_str(row["ID professeur surveillant"]),
            "Professeur surveillant": _clean_str(row["Professeur surveillant"]),
            "Source des données": _clean_str(row["Source des données"]),
        })

    df_clean = pd.DataFrame(clean_rows)
    stats = {
        "fichier": "calendrier_controles.xlsx",
        "lignes_initiales": initial_rows,
        "doublons_detectes": duplicates,
        "valeurs_manquantes": missing_count,
        "erreurs_format": format_errors,
        "lignes_corrigees": corrected_rows,
        "lignes_rejetees": len(rejected_reasons),
        "lignes_finales": len(df_clean),
        "details_rejets": "; ".join(rejected_reasons) if rejected_reasons else "Aucun",
    }
    return df_clean, stats


def clean_examens(
    df_raw: pd.DataFrame, valid_mods: set[str], valid_profs: set[str]
) -> tuple[pd.DataFrame, dict[str, Any]]:
    initial_rows = len(df_raw)
    missing_count = int(df_raw.isna().sum().sum())
    dup_mask = df_raw.duplicated(subset=["ID examen"], keep="first") & df_raw["ID examen"].notna()
    duplicates = int(dup_mask.sum())

    format_errors = 0
    corrected_rows = 0
    rejected_reasons: list[str] = []
    clean_rows = []
    seen_ids: set[str] = set()

    for idx, row in df_raw.iterrows():
        ex_id = _clean_str(row["ID examen"])
        mid = _clean_str(row["ID module"])
        pid = _clean_str(row["ID professeur surveillant"])
        fil = _clean_str(row["Code filière"])
        if not ex_id or mid not in valid_mods or pid not in valid_profs or not fil or fil.upper() not in FILIERES:
            rejected_reasons.append(f"Ligne {idx + 2}: Examen invalide ({ex_id}, {mid}, {pid})")
            continue
        if ex_id in seen_ids:
            rejected_reasons.append(f"Ligne {idx + 2}: Doublon ID examen {ex_id}")
            continue
        seen_ids.add(ex_id)

        row_modified = False
        fil_code = fil.upper()
        date_iso, d_changed = _norm_date(row["Date"])
        if d_changed or date_iso is None:
            format_errors += 1
            row_modified = True

        h_deb, c1 = _norm_time(row["Heure de début"])
        h_fin, c2 = _norm_time(row["Heure de fin"])
        if c1 or c2:
            format_errors += 1
            row_modified = True

        statut_raw = _clean_str(row["Statut des données"]) or "SIMULÉE"
        if str(row["Statut des données"]) != "SIMULÉE":
            format_errors += 1
            row_modified = True

        if _clean_str(row["Nom filière"]) != FILIERES[fil_code]:
            row_modified = True

        if row_modified:
            corrected_rows += 1

        clean_rows.append({
            "ID examen": ex_id,
            "Code filière": fil_code,
            "Nom filière": FILIERES[fil_code],
            "ID module": mid,
            "Code module": _clean_str(row["Code module"]),
            "Date": date_iso,
            "Heure de début": h_deb,
            "Heure de fin": h_fin,
            "Salle": _clean_str(row["Salle"]),
            "ID professeur surveillant": pid,
            "Source des données": _clean_str(row["Source des données"]),
            "Statut des données": "SIMULÉE" if statut_raw else "SIMULÉE",
        })

    df_clean = pd.DataFrame(clean_rows)
    stats = {
        "fichier": "calendrier_examens.xlsx",
        "lignes_initiales": initial_rows,
        "doublons_detectes": duplicates,
        "valeurs_manquantes": missing_count,
        "erreurs_format": format_errors,
        "lignes_corrigees": corrected_rows,
        "lignes_rejetees": len(rejected_reasons),
        "lignes_finales": len(df_clean),
        "details_rejets": "; ".join(rejected_reasons) if rejected_reasons else "Aucun",
    }
    return df_clean, stats


def clean_notes(
    df_raw: pd.DataFrame,
    student_filiere: dict[str, str],
    mod_filiere: dict[str, str],
) -> tuple[pd.DataFrame, dict[str, Any]]:
    initial_rows = len(df_raw)
    missing_count = int(df_raw.isna().sum().sum())
    dup_mask = df_raw.duplicated(subset=["ID note"], keep="first") & df_raw["ID note"].notna()
    duplicates = int(dup_mask.sum())

    format_errors = 0
    corrected_rows = 0
    rejected_reasons: list[str] = []
    clean_rows = []
    seen_ids: set[str] = set()
    seen_pairs: set[tuple[str, str]] = set()

    for idx, row in df_raw.iterrows():
        nid = _clean_str(row["ID note"])
        eid = _clean_str(row["ID étudiant"])
        mid = _clean_str(row["ID module"])
        if not nid or eid not in student_filiere or mid not in mod_filiere:
            rejected_reasons.append(f"Ligne {idx + 2}: Clé étrangère inexistante ({nid}, {eid}, {mid})")
            continue
        if student_filiere[eid] != mod_filiere[mid]:
            rejected_reasons.append(f"Ligne {idx + 2}: Incohérence filière étudiant/module ({eid}, {mid})")
            continue
        if nid in seen_ids or (eid, mid) in seen_pairs:
            rejected_reasons.append(f"Ligne {idx + 2}: Doublon note ({nid}, {eid}, {mid})")
            continue

        cc, c1 = _norm_float(row["Note contrôle /20"])
        ex, c2 = _norm_float(row["Note examen /20"])
        if cc is None or ex is None or not (0 <= cc <= 20) or not (0 <= ex <= 20):
            rejected_reasons.append(f"Ligne {idx + 2}: Note contrôle/examen invalide ou non numérique ({nid})")
            continue

        seen_ids.add(nid)
        seen_pairs.add((eid, mid))

        row_modified = False
        if c1 or c2:
            format_errors += 1
            row_modified = True

        fil_raw = _clean_str(row["Code filière"]) or ""
        fil_code = fil_raw.upper()
        if str(row["Code filière"]) != student_filiere[eid]:
            format_errors += 1
            row_modified = True
            fil_code = student_filiere[eid]

        expected_final = round(cc * 0.40 + ex * 0.60, 2)
        raw_final, _ = _norm_float(row["Note finale /20"])
        if raw_final != expected_final:
            row_modified = True

        expected_res = "Validé" if expected_final >= SEUIL_VALIDATION else "Non validé / Rattrapage"
        if _clean_str(row["Résultat"]) != expected_res:
            row_modified = True

        if row_modified:
            corrected_rows += 1

        clean_rows.append({
            "ID note": nid,
            "ID étudiant": eid,
            "Nom étudiant": CANONICAL_STUDENT_NAMES[eid],
            "Code filière": fil_code,
            "ID module": mid,
            "Code module": _clean_str(row["Code module"]),
            "Note contrôle /20": cc,
            "Note examen /20": ex,
            "Note finale /20": expected_final,
            "Résultat": expected_res,
            "Source des données": _clean_str(row["Source des données"]),
        })

    df_clean = pd.DataFrame(clean_rows)
    stats = {
        "fichier": "notes.xlsx",
        "lignes_initiales": initial_rows,
        "doublons_detectes": duplicates,
        "valeurs_manquantes": missing_count,
        "erreurs_format": format_errors,
        "lignes_corrigees": corrected_rows,
        "lignes_rejetees": len(rejected_reasons),
        "lignes_finales": len(df_clean),
        "details_rejets": "; ".join(rejected_reasons) if rejected_reasons else "Aucun",
    }
    return df_clean, stats


def run_cleaning(write_files: bool = True) -> tuple[dict[str, pd.DataFrame], list[dict[str, Any]]]:
    """Exécute le nettoyage complet des 7 fichiers bruts et retourne DataFrames + métriques."""
    df_etu_raw = pd.read_excel(RAW_DIR / "etudiants.xlsx", dtype=object)
    df_prof_raw = pd.read_excel(RAW_DIR / "professeurs.xlsx", dtype=object)
    df_mod_raw = pd.read_excel(RAW_DIR / "modules_filieres.xlsx", dtype=object)
    df_hor_raw = pd.read_excel(RAW_DIR / "horaires.xlsx", dtype=object)
    df_cc_raw = pd.read_excel(RAW_DIR / "calendrier_controles.xlsx", dtype=object)
    df_ex_raw = pd.read_excel(RAW_DIR / "calendrier_examens.xlsx", dtype=object)
    df_note_raw = pd.read_excel(RAW_DIR / "notes.xlsx", dtype=object)

    df_etu, st_etu = clean_etudiants(df_etu_raw)
    df_prof, st_prof = clean_professeurs(df_prof_raw)
    valid_profs = set(df_prof["ID professeur"])
    df_mod, st_mod = clean_modules(df_mod_raw, valid_profs)
    valid_mods = set(df_mod["ID module"])
    df_hor, st_hor = clean_horaires(df_hor_raw, valid_profs, valid_mods)
    df_cc, st_cc = clean_controles(df_cc_raw, valid_mods)
    df_ex, st_ex = clean_examens(df_ex_raw, valid_mods, valid_profs)

    student_filiere = dict(zip(df_etu["ID étudiant"], df_etu["Code filière"]))
    mod_filiere = dict(zip(df_mod["ID module"], df_mod["Code filière"]))
    df_note, st_note = clean_notes(df_note_raw, student_filiere, mod_filiere)

    cleaned_dfs = {
        "etudiants.xlsx": df_etu,
        "professeurs.xlsx": df_prof,
        "modules_filieres.xlsx": df_mod,
        "horaires.xlsx": df_hor,
        "calendrier_controles.xlsx": df_cc,
        "calendrier_examens.xlsx": df_ex,
        "notes.xlsx": df_note,
    }
    stats_list = [st_etu, st_prof, st_mod, st_hor, st_cc, st_ex, st_note]

    if write_files:
        CLEANED_DIR.mkdir(parents=True, exist_ok=True)
        sheet_map = {
            "etudiants.xlsx": "Étudiants",
            "professeurs.xlsx": "Professeurs",
            "modules_filieres.xlsx": "Modules_Filières",
            "horaires.xlsx": "Horaires",
            "calendrier_controles.xlsx": "Contrôles",
            "calendrier_examens.xlsx": "Examens",
            "notes.xlsx": "Notes",
        }
        for filename, df in cleaned_dfs.items():
            save_formatted_excel(df, CLEANED_DIR / filename, sheet_name=sheet_map[filename])
            print(f"[CLEANED] {filename}: {len(df)} lignes propres -> {CLEANED_DIR / filename}")

    return cleaned_dfs, stats_list


if __name__ == "__main__":
    run_cleaning(write_files=True)
