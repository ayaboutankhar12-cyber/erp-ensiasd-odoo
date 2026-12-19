# -*- coding: utf-8 -*-
"""Générateur des 7 fichiers Excel bruités (data/raw_excel/) pour le projet ERP ENSIASD.

Toutes les données officielles (filières, emplois du temps, contrôles continus,
professeurs et affectations obligatoires) sont fidèlement respectées.
Des imperfections réalistes et artificielles sont injectées uniquement dans
data/raw_excel/ afin de démontrer le pipeline de Data Cleaning.
"""

from __future__ import annotations

import datetime as dt
import random
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
import pandas as pd

BASE_DIR = Path(__file__).resolve().parent.parent
RAW_DIR = BASE_DIR / "data" / "raw_excel"
CLEANED_DIR = BASE_DIR / "data" / "cleaned"
REPORT_DIR = BASE_DIR / "data" / "quality_reports"

ANNEE_UNIVERSITAIRE = "2026-2027"
SEMESTRE = "S3"
SESSION = "Automne"
SEUIL_VALIDATION = 12.0

FILIERES = {
    "MGSI": "Management et Gouvernance des Systèmes d'Information",
    "IL": "Ingénierie Logicielle",
}

# Liste officielle des 32 étudiants avec conservation exacte de « Nom complet »
# (ID, Nom complet, Nom, Prénom, Code filière, Statut affectation)
STUDENTS_REF = [
    ("ETU001", "Mossi Ikrame", "Mossi", "Ikrame", "MGSI", "Confirmée (officielle - convocation)"),
    ("ETU002", "Boutankhar Aya", "Boutankhar", "Aya", "MGSI", "Confirmée (obligatoire)"),
    ("ETU003", "Firdaous Khalil", "Khalil", "Firdaous", "MGSI", "Simulée (non officielle)"),
    ("ETU004", "Jannate Hida", "Hida", "Jannate", "MGSI", "Simulée (non officielle)"),
    ("ETU005", "Aicha Elfilali", "Elfilali", "Aicha", "MGSI", "Simulée (non officielle)"),
    ("ETU006", "Hiba Akroud", "Akroud", "Hiba", "MGSI", "Simulée (non officielle)"),
    ("ETU007", "Sanae Rachid", "Rachid", "Sanae", "MGSI", "Simulée (non officielle)"),
    ("ETU008", "Fatimazahra Idir", "Idir", "Fatimazahra", "MGSI", "Simulée (non officielle)"),
    ("ETU009", "Salma El Amrani", "El Amrani", "Salma", "MGSI", "Simulée (non officielle)"),
    ("ETU010", "Youssef Benali", "Benali", "Youssef", "MGSI", "Simulée (non officielle)"),
    ("ETU011", "Imane Alaoui", "Alaoui", "Imane", "MGSI", "Simulée (non officielle)"),
    ("ETU012", "Hamza Berrada", "Berrada", "Hamza", "MGSI", "Simulée (non officielle)"),
    ("ETU013", "Sara Tazi", "Tazi", "Sara", "MGSI", "Simulée (non officielle)"),
    ("ETU014", "Oumaima El Mansouri", "El Mansouri", "Oumaima", "MGSI", "Simulée (non officielle)"),
    ("ETU015", "Anas Chraibi", "Chraibi", "Anas", "MGSI", "Simulée (non officielle)"),
    ("ETU016", "Maryam Fassi", "Fassi", "Maryam", "MGSI", "Simulée (non officielle)"),
    ("ETU017", "Ayoub El Idrissi", "El Idrissi", "Ayoub", "IL", "Simulée (non officielle)"),
    ("ETU018", "Kawtar Bennis", "Bennis", "Kawtar", "IL", "Simulée (non officielle)"),
    ("ETU019", "Mehdi Ouazzani", "Ouazzani", "Mehdi", "IL", "Simulée (non officielle)"),
    ("ETU020", "Nour El Houda Amrani", "Amrani", "Nour El Houda", "IL", "Simulée (non officielle)"),
    ("ETU021", "Soukaina Lahlou", "Lahlou", "Soukaina", "IL", "Simulée (non officielle)"),
    ("ETU022", "Zakaria Ait Lahcen", "Ait Lahcen", "Zakaria", "IL", "Simulée (non officielle)"),
    ("ETU023", "Ghita Bennani", "Bennani", "Ghita", "IL", "Simulée (non officielle)"),
    ("ETU024", "Amine El Khatib", "El Khatib", "Amine", "IL", "Simulée (non officielle)"),
    ("ETU025", "Chaimae Boulahya", "Boulahya", "Chaimae", "IL", "Simulée (non officielle)"),
    ("ETU026", "Othmane Ziani", "Ziani", "Othmane", "IL", "Simulée (non officielle)"),
    ("ETU027", "Lina El Haddad", "El Haddad", "Lina", "IL", "Simulée (non officielle)"),
    ("ETU028", "Rania Saidi", "Saidi", "Rania", "IL", "Simulée (non officielle)"),
    ("ETU029", "Bilal Azzouzi", "Azzouzi", "Bilal", "IL", "Simulée (non officielle)"),
    ("ETU030", "Malak Tahiri", "Tahiri", "Malak", "IL", "Simulée (non officielle)"),
    ("ETU031", "Zemzmi Alaoui Inas", "Zemzmi Alaoui", "Inas", "IL", "Confirmée (obligatoire)"),
    ("ETU032", "Aftati Wissal", "Aftati", "Wissal", "IL", "Confirmée (obligatoire)"),
]

# 12 professeurs uniques (AZOUZI Hassan affecté à Langues Française IL ; Mohamed EL OUARDI uniquement MGSI)
PROFESSORS_REF = [
    ("PROF001", "SAAD BASMA", "SAAD", "BASMA", "M234 (MGSI), M237 (IL)", "MGSI, IL"),
    ("PROF002", "RASSAM LATIFA", "RASSAM", "LATIFA", "M232 (MGSI), M231 (IL)", "MGSI, IL"),
    ("PROF003", "Mohamed EL OUARDI", "EL OUARDI", "Mohamed", "M231_1 (MGSI)", "MGSI"),
    ("PROF004", "EL BICHRI Fadila", "EL BICHRI", "Fadila", "M237_1 (MGSI), M232_1 (IL)", "MGSI, IL"),
    ("PROF005", "Mohamed HIKAL", "HIKAL", "Mohamed", "M231_2 (MGSI), M235_1 (IL)", "MGSI, IL"),
    ("PROF006", "EL-ATEIF SARA", "EL-ATEIF", "SARA", "M235 (MGSI)", "MGSI"),
    ("PROF007", "LAASSAM BRAHIM", "LAASSAM", "BRAHIM", "M233 (MGSI), M236 (IL)", "MGSI, IL"),
    ("PROF008", "BOUJERFAOUI SAID", "BOUJERFAOUI", "SAID", "M236 (MGSI)", "MGSI"),
    ("PROF009", "SMIMITE OUSSAMA", "SMIMITE", "OUSSAMA", "M233_1 (IL)", "IL"),
    ("PROF010", "EL HADRI Wijdane", "EL HADRI", "Wijdane", "M233_2 (IL)", "IL"),
    ("PROF011", "AIT MAIT HIND", "AIT MAIT", "HIND", "M234 (IL)", "IL"),
    ("PROF012", "AZOUZI Hassan", "AZOUZI", "Hassan", "M235_2 (IL)", "IL"),
]

# 17 modules (8 MGSI + 9 IL)
MODULES_REF = [
    ("MOD001", "M231_1", "Langue française", "MGSI", "PROF003", "Mohamed EL OUARDI"),
    ("MOD002", "M231_2", "Langue Anglaise", "MGSI", "PROF005", "Mohamed HIKAL"),
    ("MOD003", "M232", "Gestion de projet et Génie logiciel", "MGSI", "PROF002", "RASSAM LATIFA"),
    ("MOD004", "M233", "Administration des Bases de données Avancées", "MGSI", "PROF007", "LAASSAM BRAHIM"),
    ("MOD005", "M234", "Progiciels de gestion intégrée ERP", "MGSI", "PROF001", "SAAD BASMA"),
    ("MOD006", "M235", "Audit des SI", "MGSI", "PROF006", "EL-ATEIF SARA"),
    ("MOD007", "M236", "Systèmes d'Information Distribués", "MGSI", "PROF008", "BOUJERFAOUI SAID"),
    ("MOD008", "M237_1", "Transformation Digitale", "MGSI", "PROF004", "EL BICHRI Fadila"),
    ("MOD009", "M231", "Gestion de projet et Génie logiciel", "IL", "PROF002", "RASSAM LATIFA"),
    ("MOD010", "M232_1", "Transformation Digitale", "IL", "PROF004", "EL BICHRI Fadila"),
    ("MOD011", "M233_1", "Théorie des langages et compilation", "IL", "PROF009", "SMIMITE OUSSAMA"),
    ("MOD012", "M233_2", "Informatique quantique", "IL", "PROF010", "EL HADRI Wijdane"),
    ("MOD013", "M234", "POO en C++ et Applications", "IL", "PROF011", "AIT MAIT HIND"),
    ("MOD014", "M235_1", "Langue Anglaise", "IL", "PROF005", "Mohamed HIKAL"),
    ("MOD015", "M235_2", "Langues Française", "IL", "PROF012", "AZOUZI Hassan"),
    ("MOD016", "M236", "Développement WEB JEE", "IL", "PROF007", "LAASSAM BRAHIM"),
    ("MOD017", "M237", "Programmation Python", "IL", "PROF001", "SAAD BASMA"),
]

# 50 séances officielles (23 MGSI + 27 IL)
SCHEDULES_REF = [
    # MGSI (23 séances)
    ("HOR001", "PROF001", "MOD005", "MGSI", "Lundi", "08:30", "10:15", "CM", "Tous", "Salle 12"),
    ("HOR002", "PROF001", "MOD005", "MGSI", "Lundi", "08:30", "10:15", "TP", "G1", "Salle 2 INFO"),
    ("HOR003", "PROF001", "MOD005", "MGSI", "Lundi", "10:30", "12:15", "TD", "Tous", "Salle 12"),
    ("HOR004", "PROF001", "MOD005", "MGSI", "Lundi", "10:30", "12:15", "TP", "G2", "Salle 2 INFO"),
    ("HOR005", "PROF002", "MOD003", "MGSI", "Lundi", "14:30", "16:15", "CM", "Tous", "Amphi 1"),
    ("HOR006", "PROF003", "MOD001", "MGSI", "Mardi", "08:30", "10:15", "CM", "Tous", "Amphi 3"),
    ("HOR007", "PROF004", "MOD008", "MGSI", "Mardi", "10:30", "12:15", "CM", "Tous", "Amphi 1"),
    ("HOR008", "PROF005", "MOD002", "MGSI", "Mardi", "14:30", "16:15", "CM", "Tous", "Amphi 3"),
    ("HOR009", "PROF002", "MOD003", "MGSI", "Mercredi", "10:30", "12:15", "TD", "Tous", "Salle 10"),
    ("HOR010", "PROF006", "MOD006", "MGSI", "Mercredi", "14:30", "16:15", "CM", "Tous", "Salle 10"),
    ("HOR011", "PROF006", "MOD006", "MGSI", "Mercredi", "14:30", "16:15", "TP", "G2", "Espace CODING"),
    ("HOR012", "PROF006", "MOD006", "MGSI", "Mercredi", "16:30", "18:15", "CM", "Tous", "Salle 10"),
    ("HOR013", "PROF006", "MOD006", "MGSI", "Mercredi", "16:30", "18:15", "TP", "G1", "Espace CODING"),
    ("HOR014", "PROF007", "MOD004", "MGSI", "Jeudi", "08:30", "10:15", "CM", "Tous", "Salle 10"),
    ("HOR015", "PROF007", "MOD004", "MGSI", "Jeudi", "08:30", "10:15", "TP", "G1", "Salle 2 INFO"),
    ("HOR016", "PROF007", "MOD004", "MGSI", "Jeudi", "10:30", "12:15", "TD", "Tous", "Salle 10"),
    ("HOR017", "PROF007", "MOD004", "MGSI", "Jeudi", "10:30", "12:15", "TP", "G2", "Salle 2 INFO"),
    ("HOR018", "PROF002", "MOD003", "MGSI", "Jeudi", "14:30", "16:15", "TP", "G1", "Salle 4 INFO"),
    ("HOR019", "PROF008", "MOD007", "MGSI", "Jeudi", "14:30", "16:15", "TP", "G2", "Salle 3 INFO"),
    ("HOR020", "PROF002", "MOD003", "MGSI", "Jeudi", "16:30", "18:15", "TP", "G2", "Salle 4 INFO"),
    ("HOR021", "PROF008", "MOD007", "MGSI", "Jeudi", "16:30", "18:15", "TP", "G1", "Salle 3 INFO"),
    ("HOR022", "PROF008", "MOD007", "MGSI", "Vendredi", "14:30", "16:15", "CM", "Tous", "Salle 6"),
    ("HOR023", "PROF008", "MOD007", "MGSI", "Vendredi", "16:30", "18:15", "TD", "Tous", "Salle 6"),
    # IL (27 séances)
    ("HOR024", "PROF009", "MOD011", "IL", "Lundi", "08:30", "10:15", "TP", "G1", "Salle 4 INFO"),
    ("HOR025", "PROF010", "MOD012", "IL", "Lundi", "08:30", "10:15", "TP", "G1", "Salle 4 INFO"),
    ("HOR026", "PROF009", "MOD011", "IL", "Lundi", "10:30", "12:15", "TP", "G2", "Salle 4 INFO"),
    ("HOR027", "PROF010", "MOD012", "IL", "Lundi", "10:30", "12:15", "TP", "G2", "Salle 4 INFO"),
    ("HOR028", "PROF002", "MOD009", "IL", "Lundi", "14:30", "16:15", "CM", "Tous", "Amphi 1"),
    ("HOR029", "PROF002", "MOD009", "IL", "Lundi", "16:30", "18:15", "TD", "Tous", "Salle 10"),
    ("HOR030", "PROF004", "MOD010", "IL", "Mardi", "10:30", "12:15", "CM", "Tous", "Amphi 1"),
    ("HOR031", "PROF005", "MOD014", "IL", "Mardi", "14:30", "16:15", "CM", "Tous", "Amphi 3"),
    ("HOR032", "PROF012", "MOD015", "IL", "Mardi", "16:30", "18:15", "CM", "Tous", "Amphi 1"),
    ("HOR033", "PROF009", "MOD011", "IL", "Mercredi", "08:30", "10:15", "CM", "Tous", "Salle 10"),
    ("HOR034", "PROF010", "MOD012", "IL", "Mercredi", "08:30", "10:15", "CM", "Tous", "Salle 10"),
    ("HOR035", "PROF009", "MOD011", "IL", "Mercredi", "10:30", "12:15", "TD", "Tous", "Salle 10"),
    ("HOR036", "PROF010", "MOD012", "IL", "Mercredi", "10:30", "12:15", "TD", "Tous", "Salle 10"),
    ("HOR037", "PROF011", "MOD013", "IL", "Mercredi", "14:30", "16:15", "TP", "G1", "Salle 5 INFO"),
    ("HOR038", "PROF001", "MOD017", "IL", "Mercredi", "14:30", "16:15", "TP", "G2", "Salle 3 INFO"),
    ("HOR039", "PROF011", "MOD013", "IL", "Mercredi", "16:30", "18:15", "TP", "G2", "Salle 5 INFO"),
    ("HOR040", "PROF001", "MOD017", "IL", "Mercredi", "16:30", "18:15", "TP", "G1", "Salle 3 INFO"),
    ("HOR041", "PROF011", "MOD013", "IL", "Jeudi", "08:30", "10:15", "CM", "Tous", "Salle 9"),
    ("HOR042", "PROF011", "MOD013", "IL", "Jeudi", "10:30", "12:15", "TD", "Tous", "Salle 9"),
    ("HOR043", "PROF007", "MOD016", "IL", "Jeudi", "14:30", "16:15", "TP", "G1", "Salle 5 INFO"),
    ("HOR044", "PROF002", "MOD009", "IL", "Jeudi", "14:30", "16:15", "TP", "G2", "Salle 4 INFO"),
    ("HOR045", "PROF007", "MOD016", "IL", "Jeudi", "16:30", "18:15", "TP", "G2", "Salle 5 INFO"),
    ("HOR046", "PROF002", "MOD009", "IL", "Jeudi", "16:30", "18:15", "TP", "G1", "Salle 4 INFO"),
    ("HOR047", "PROF007", "MOD016", "IL", "Vendredi", "08:30", "10:15", "CM", "Tous", "Salle 10"),
    ("HOR048", "PROF007", "MOD016", "IL", "Vendredi", "10:30", "12:15", "TD", "Tous", "Salle 10"),
    ("HOR049", "PROF001", "MOD017", "IL", "Vendredi", "14:30", "16:15", "CM", "Tous", "Salle 8"),
    ("HOR050", "PROF001", "MOD017", "IL", "Vendredi", "16:30", "18:15", "TD", "Tous", "Salle 8"),
]

# 16 contrôles continus (8 MGSI + 8 IL)
CONTROLS_REF = [
    # MGSI (convocation individuelle)
    ("CC001", "MGSI", "MOD008", "M237_1", "Transformation Digitale", "2026-11-03", "08:30", "10:00", "Amphi 3", "Non précisé", "Non précisé dans la source", "Non précisé", "Non précisé dans la source", "Convocation individuelle MGSI (D135462372) - Officielle"),
    ("CC002", "MGSI", "MOD001", "M231_1", "Langue française", "2026-11-03", "10:30", "12:00", "Amphi 3", "Non précisé", "Non précisé dans la source", "Non précisé", "Non précisé dans la source", "Convocation individuelle MGSI (D135462372) - Officielle"),
    ("CC003", "MGSI", "MOD002", "M231_2", "Langue Anglaise", "2026-11-04", "14:30", "16:00", "Salle 11", "Non précisé", "Non précisé dans la source", "Non précisé", "Non précisé dans la source", "Convocation individuelle MGSI (D135462372) - Officielle"),
    ("CC004", "MGSI", "MOD003", "M232", "Gestion de projet et Génie logiciel", "2026-11-04", "16:30", "18:00", "Salle 11", "Non précisé", "Non précisé dans la source", "Non précisé", "Non précisé dans la source", "Convocation individuelle MGSI (D135462372) - Officielle"),
    ("CC005", "MGSI", "MOD006", "M235", "Audit des SI", "2026-11-09", "08:30", "10:00", "Amphi 3", "Non précisé", "Non précisé dans la source", "Non précisé", "Non précisé dans la source", "Convocation individuelle MGSI (D135462372) - Officielle"),
    ("CC006", "MGSI", "MOD007", "M236", "Systèmes d'Information Distribués", "2026-11-09", "10:30", "12:00", "Amphi 1", "Non précisé", "Non précisé dans la source", "Non précisé", "Non précisé dans la source", "Convocation individuelle MGSI (D135462372) - Officielle"),
    ("CC007", "MGSI", "MOD004", "M233", "Administration des Bases de données Avancées", "2026-11-10", "14:30", "16:00", "Amphi 1", "Non précisé", "Non précisé dans la source", "Non précisé", "Non précisé dans la source", "Convocation individuelle MGSI (D135462372) - Officielle"),
    ("CC008", "MGSI", "MOD005", "M234", "Progiciels de gestion intégrée ERP", "2026-11-10", "16:30", "18:00", "Amphi 1", "Non précisé", "Non précisé dans la source", "Non précisé", "Non précisé dans la source", "Convocation individuelle MGSI (D135462372) - Officielle"),
    # IL (calendrier général)
    ("CC009", "IL", "MOD010", "M232_1", "Transformation Digitale", "2026-11-03", "08:30", "10:00", "Amphi 2", "PROF004", "EL BICHRI Fadila", "Non précisé", "Non précisé dans la source", "Calendrier général contrôles IL - Officiel"),
    ("CC010", "IL", "MOD015", "M235_2", "Langues Française", "2026-11-03", "10:30", "12:00", "Amphi 2", "PROF012", "AZOUZI Hassan", "Non précisé", "Non précisé dans la source", "Calendrier général contrôles IL - Officiel"),
    ("CC011", "IL", "MOD014", "M235_1", "Langue Anglaise", "2026-11-04", "14:30", "16:00", "Salle 8, Salle 9", "PROF005", "HIKAL Mohamed", "Non précisé", "Non précisé dans la source", "Calendrier général contrôles IL - Officiel"),
    ("CC012", "IL", "MOD009", "M231", "Gestion de projet et Génie logiciel", "2026-11-04", "16:30", "18:00", "Salle 8, Salle 9", "PROF002", "RASSAM Latifa", "Non précisé", "Non précisé dans la source", "Calendrier général contrôles IL - Officiel"),
    ("CC013", "IL", "MOD011", "M233_1", "Théorie des langages et compilation", "2026-11-09", "08:30", "10:00", "Salle 8, Salle 9", "PROF009", "SMIMITE Oussama", "Non précisé", "Non précisé dans la source", "Calendrier général contrôles IL - Officiel"),
    ("CC014", "IL", "MOD013", "M234", "POO en C++ et Applications", "2026-11-09", "10:30", "12:00", "Salle 8, Salle 9", "PROF011", "AIT MAIT Hind", "Non précisé", "Non précisé dans la source", "Calendrier général contrôles IL - Officiel"),
    ("CC015", "IL", "MOD016", "M236", "Développement WEB JEE", "2026-11-10", "14:30", "16:00", "Amphi 2", "PROF007", "LAASSAM Brahim", "Non précisé", "Non précisé dans la source", "Calendrier général contrôles IL - Officiel"),
    ("CC016", "IL", "MOD017", "M237", "Programmation Python", "2026-11-10", "16:30", "18:00", "Amphi 2", "PROF001", "SAAD Basma", "Non précisé", "Non précisé dans la source", "Calendrier général contrôles IL - Officiel"),
]

# 17 examens simulés en janvier 2027 (aucun chevauchement horaire intra-filière ni inter-salles)
EXAMS_REF = [
    # MGSI (8 examens)
    ("EXAM001", "MGSI", "MOD001", "M231_1", "2027-01-11", "08:30", "10:30", "Amphi 3 (Simulé)", "PROF003"),
    ("EXAM002", "MGSI", "MOD002", "M231_2", "2027-01-11", "14:30", "16:30", "Amphi 3 (Simulé)", "PROF005"),
    ("EXAM003", "MGSI", "MOD003", "M232", "2027-01-12", "08:30", "10:30", "Amphi 1 (Simulé)", "PROF002"),
    ("EXAM004", "MGSI", "MOD004", "M233", "2027-01-13", "08:30", "10:30", "Amphi 1 (Simulé)", "PROF007"),
    ("EXAM005", "MGSI", "MOD005", "M234", "2027-01-14", "08:30", "10:30", "Salle 12 (Simulé)", "PROF001"),
    ("EXAM006", "MGSI", "MOD006", "M235", "2027-01-15", "08:30", "10:30", "Salle 10 (Simulé)", "PROF006"),
    ("EXAM007", "MGSI", "MOD007", "M236", "2027-01-18", "08:30", "10:30", "Amphi 1 (Simulé)", "PROF008"),
    ("EXAM008", "MGSI", "MOD008", "M237_1", "2027-01-19", "08:30", "10:30", "Amphi 3 (Simulé)", "PROF004"),
    # IL (9 examens)
    ("EXAM009", "IL", "MOD009", "M231", "2027-01-11", "08:30", "10:30", "Amphi 2 (Simulé)", "PROF002"),
    ("EXAM010", "IL", "MOD010", "M232_1", "2027-01-12", "08:30", "10:30", "Amphi 2 (Simulé)", "PROF004"),
    ("EXAM011", "IL", "MOD011", "M233_1", "2027-01-13", "08:30", "10:30", "Salle 8, Salle 9 (Simulé)", "PROF009"),
    ("EXAM012", "IL", "MOD012", "M233_2", "2027-01-13", "14:30", "16:30", "Salle 8, Salle 9 (Simulé)", "PROF010"),
    ("EXAM013", "IL", "MOD013", "M234", "2027-01-14", "08:30", "10:30", "Salle 8, Salle 9 (Simulé)", "PROF011"),
    ("EXAM014", "IL", "MOD014", "M235_1", "2027-01-15", "08:30", "10:30", "Amphi 2 (Simulé)", "PROF005"),
    ("EXAM015", "IL", "MOD015", "M235_2", "2027-01-18", "08:30", "10:30", "Amphi 2 (Simulé)", "PROF012"),
    ("EXAM016", "IL", "MOD016", "M236", "2027-01-19", "08:30", "10:30", "Amphi 2 (Simulé)", "PROF007"),
    ("EXAM017", "IL", "MOD017", "M237", "2027-01-19", "14:30", "16:30", "Amphi 2 (Simulé)", "PROF001"),
]


def _slug(text: str) -> str:
    """Normalise un texte en identifiant ASCII pour générer les emails fictifs."""
    replacements = {
        "é": "e", "è": "e", "ê": "e", "ë": "e",
        "à": "a", "â": "a", "î": "i", "ï": "i",
        "ô": "o", "ù": "u", "û": "u", "ç": "c",
        "'": "", "-": "", " ": ".",
    }
    res = text.strip().lower()
    for src, dst in replacements.items():
        res = res.replace(src, dst)
    while ".." in res:
        res = res.replace("..", ".")
    return res.strip(".")


def save_formatted_excel(df: pd.DataFrame, filepath: Path, sheet_name: str = "Données") -> None:
    """Écrit un DataFrame dans Excel avec mise en forme homogène, filtres et largeurs adaptées."""
    filepath.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(filepath, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name=sheet_name)
        ws = writer.sheets[sheet_name]

        header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
        header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        body_font = Font(name="Calibri", size=10)
        zebra_fill = PatternFill(start_color="F5F8FC", end_color="F5F8FC", fill_type="solid")

        max_row = ws.max_row
        max_col = ws.max_column
        ws.auto_filter.ref = f"A1:{get_column_letter(max_col)}{max_row}"
        ws.freeze_panes = "A2"

        for col_idx in range(1, max_col + 1):
            cell = ws.cell(row=1, column=col_idx)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.row_dimensions[1].height = 26

        for row_idx in range(2, max_row + 1):
            for col_idx in range(1, max_col + 1):
                c = ws.cell(row=row_idx, column=col_idx)
                c.font = body_font
                c.alignment = Alignment(vertical="center")
                if row_idx % 2 == 1:
                    c.fill = zebra_fill

        for col_idx in range(1, max_col + 1):
            col_letter = get_column_letter(col_idx)
            max_len = 0
            for row_idx in range(1, max_row + 1):
                val = ws.cell(row=row_idx, column=col_idx).value
                text = str(val) if val is not None else ""
                max_len = max(max_len, len(text))
            ws.column_dimensions[col_letter].width = min(max(max_len + 4, 12), 48)


def build_clean_dataframes() -> dict[str, pd.DataFrame]:
    """Construit les 7 DataFrames de référence (propres) avant injection de bruit."""
    # 1. Étudiants
    etu_rows = []
    for idx, (eid, full_name, nom, prenom, filiere, statut) in enumerate(STUDENTS_REF, start=1):
        email = f"{_slug(prenom)}.{_slug(nom)}@ensiasd-etu.ma"
        phone = f"+212 6{10 + idx:02d} {20 + idx:02d} {30 + idx:02d} {40 + idx:02d}"
        etu_rows.append({
            "ID étudiant": eid,
            "Nom complet": full_name,
            "Nom": nom,
            "Prénom": prenom,
            "Email": email,
            "Téléphone": phone,
            "Code filière": filiere,
            "Nom de la filière": FILIERES[filiere],
            "Année universitaire": ANNEE_UNIVERSITAIRE,
            "Semestre": SEMESTRE,
            "Statut affectation": statut,
        })
    df_etudiants = pd.DataFrame(etu_rows)

    # 2. Professeurs
    prof_rows = []
    for idx, (pid, full_name, nom, prenom, mods, filieres) in enumerate(PROFESSORS_REF, start=1):
        email = f"{_slug(prenom)}.{_slug(nom)}@ensiasd-prof.ma"
        phone = f"+212 6{50 + idx:02d} {11 + idx:02d} {22 + idx:02d} {33 + idx:02d}"
        prof_rows.append({
            "ID professeur": pid,
            "Nom complet": full_name,
            "Nom": nom,
            "Prénom": prenom,
            "Email fictif": email,
            "Téléphone fictif": phone,
            "Modules enseignés": mods,
            "Filière(s)": filieres,
        })
    df_professeurs = pd.DataFrame(prof_rows)

    # 3. Modules et filières
    mod_rows = []
    for mid, code, nom_mod, filiere, pid, prof_name in MODULES_REF:
        mod_rows.append({
            "ID module": mid,
            "Code module": code,
            "Nom du module": nom_mod,
            "Code filière": filiere,
            "Nom de la filière": FILIERES[filiere],
            "ID professeur responsable": pid,
            "Nom du professeur": prof_name,
        })
    df_modules = pd.DataFrame(mod_rows)

    # 4. Horaires d'enseignement
    hor_rows = []
    for hid, pid, mid, filiere, jour, h_deb, h_fin, t_seance, groupe, salle in SCHEDULES_REF:
        hor_rows.append({
            "ID horaire": hid,
            "ID professeur": pid,
            "ID module": mid,
            "Filière": filiere,
            "Jour": jour,
            "Heure de début": h_deb,
            "Heure de fin": h_fin,
            "Type de séance": t_seance,
            "Groupe": groupe,
            "Salle": salle,
            "Année universitaire": ANNEE_UNIVERSITAIRE,
            "Semestre": SEMESTRE,
        })
    df_horaires = pd.DataFrame(hor_rows)

    # 5. Calendrier des contrôles continus
    cc_rows = []
    for cid, filiere, mid, code, nom_mod, date_str, h_deb, h_fin, salle, pid_resp, resp_name, pid_surv, surv_name, src in CONTROLS_REF:
        cc_rows.append({
            "ID contrôle": cid,
            "Code filière": filiere,
            "ID module": mid,
            "Code module": code,
            "Nom du module": nom_mod,
            "Date": date_str,
            "Heure de début": h_deb,
            "Heure de fin": h_fin,
            "Salle": salle,
            "ID professeur responsable": pid_resp,
            "Professeur responsable": resp_name,
            "ID professeur surveillant": pid_surv,
            "Professeur surveillant": surv_name,
            "Source des données": src,
        })
    df_controles = pd.DataFrame(cc_rows)

    # 6. Calendrier des examens (SIMULÉ)
    exam_rows = []
    for ex_id, filiere, mid, code, date_str, h_deb, h_fin, salle, pid_surv in EXAMS_REF:
        exam_rows.append({
            "ID examen": ex_id,
            "Code filière": filiere,
            "Nom filière": FILIERES[filiere],
            "ID module": mid,
            "Code module": code,
            "Date": date_str,
            "Heure de début": h_deb,
            "Heure de fin": h_fin,
            "Salle": salle,
            "ID professeur surveillant": pid_surv,
            "Source des données": "Calendrier généré pour démonstration (aucun calendrier officiel d'examens)",
            "Statut des données": "SIMULÉE",
        })
    df_examens = pd.DataFrame(exam_rows)

    # 7. Notes des étudiants (SIMULÉES, 272 lignes, seuil 12/20)
    rng = random.Random(20262027)
    mods_by_filiere = {
        "MGSI": [m for m in MODULES_REF if m[3] == "MGSI"],
        "IL": [m for m in MODULES_REF if m[3] == "IL"],
    }
    note_rows = []
    note_idx = 1
    for eid, full_name, _nom, _prenom, filiere, _statut in STUDENTS_REF:
        for mid, code, _nom_mod, _f, _pid, _pname in mods_by_filiere[filiere]:
            note_cc = round(rng.uniform(8.0, 18.5), 2)
            note_ex = round(rng.uniform(7.5, 19.0), 2)
            note_fin = round(note_cc * 0.40 + note_ex * 0.60, 2)
            resultat = "Validé" if note_fin >= SEUIL_VALIDATION else "Non validé / Rattrapage"
            note_rows.append({
                "ID note": f"NOTE{note_idx:03d}",
                "ID étudiant": eid,
                "Nom étudiant": full_name,
                "Code filière": filiere,
                "ID module": mid,
                "Code module": code,
                "Note contrôle /20": note_cc,
                "Note examen /20": note_ex,
                "Note finale /20": note_fin,
                "Résultat": resultat,
                "Source des données": "SIMULÉE (démonstration - aucun relevé officiel fourni)",
            })
            note_idx += 1
    df_notes = pd.DataFrame(note_rows)

    return {
        "etudiants.xlsx": df_etudiants,
        "professeurs.xlsx": df_professeurs,
        "modules_filieres.xlsx": df_modules,
        "horaires.xlsx": df_horaires,
        "calendrier_controles.xlsx": df_controles,
        "calendrier_examens.xlsx": df_examens,
        "notes.xlsx": df_notes,
    }


def inject_realistic_noise(dfs: dict[str, pd.DataFrame]) -> dict[str, pd.DataFrame]:
    """Ajoute du bruit artificiel réaliste dans les 7 DataFrames pour data/raw_excel/."""
    noisy = {k: v.copy() for k, v in dfs.items()}

    # 1. etudiants.xlsx : espaces, casse, valeurs manquantes récupérables + 2 doublons + 1 ligne invalide
    df = noisy["etudiants.xlsx"]
    df.loc[0, "Nom complet"] = "  mossi ikrame  "
    df.loc[0, "Code filière"] = "mgsi"
    df.loc[2, "Email"] = "  firdaous.khalil@ENSIASD-ETU.MA "
    df.loc[4, "Téléphone"] = "0615253545"
    df.loc[6, "Nom de la filière"] = None
    df.loc[9, "Année universitaire"] = None
    df.loc[18, "Semestre"] = " s3 "
    df.loc[22, "Code filière"] = " il "
    dup_rows = df.iloc[[0, 16]].copy()
    bad_row = {
        "ID étudiant": None,
        "Nom complet": "   ",
        "Nom": None,
        "Prénom": None,
        "Email": "invalide",
        "Téléphone": None,
        "Code filière": "INCONNU",
        "Nom de la filière": None,
        "Année universitaire": None,
        "Semestre": None,
        "Statut affectation": "Bruit test",
    }
    noisy["etudiants.xlsx"] = pd.concat([df, dup_rows, pd.DataFrame([bad_row])], ignore_index=True)

    # 2. professeurs.xlsx : espaces, casse, téléphone non formaté + 1 doublon
    df = noisy["professeurs.xlsx"]
    df.loc[1, "Email fictif"] = "  LATIFA.RASSAM@ENSIASD-PROF.MA "
    df.loc[5, "Téléphone fictif"] = "0656172839"
    df.loc[11, "Filière(s)"] = " il "
    noisy["professeurs.xlsx"] = pd.concat([df, df.iloc[[11]].copy()], ignore_index=True)

    # 3. modules_filieres.xlsx : espaces, casse + 1 doublon
    df = noisy["modules_filieres.xlsx"]
    df.loc[4, "Code filière"] = " mgsi "
    df.loc[14, "Nom du professeur"] = " azouzi hassan "
    df.loc[10, "Nom de la filière"] = None
    noisy["modules_filieres.xlsx"] = pd.concat([df, df.iloc[[0]].copy()], ignore_index=True)

    # 4. horaires.xlsx : casse jour/type, espaces salle/heure + 2 doublons + 1 ligne invalide
    df = noisy["horaires.xlsx"]
    df.loc[0, "Jour"] = " lundi "
    df.loc[5, "Type de séance"] = "cm"
    df.loc[12, "Groupe"] = " g1 "
    df.loc[31, "Heure de début"] = "16h30"
    df.loc[31, "Heure de fin"] = "18h15"
    df.loc[40, "Année universitaire"] = None
    bad_hor = {
        "ID horaire": "HOR999",
        "ID professeur": "PROF999",
        "ID module": None,
        "Filière": "MGSI",
        "Jour": "Lundi",
        "Heure de début": "08:30",
        "Heure de fin": "10:15",
        "Type de séance": "CM",
        "Groupe": "Tous",
        "Salle": "Salle X",
        "Année universitaire": ANNEE_UNIVERSITAIRE,
        "Semestre": SEMESTRE,
    }
    noisy["horaires.xlsx"] = pd.concat([df, df.iloc[[0, 31]].copy(), pd.DataFrame([bad_hor])], ignore_index=True)

    # 5. calendrier_controles.xlsx : formats de dates incohérents, heures avec 'h', espaces + 1 doublon
    df = noisy["calendrier_controles.xlsx"]
    df.loc[0, "Date"] = "03/11/2026"
    df.loc[2, "Date"] = "04-11-2026"
    df.loc[9, "Date"] = "2026/11/03"
    df.loc[9, "Heure de début"] = "10h30"
    df.loc[12, "Code filière"] = " il "
    noisy["calendrier_controles.xlsx"] = pd.concat([df, df.iloc[[9]].copy()], ignore_index=True)

    # 6. calendrier_examens.xlsx : formats de dates incohérents, casse statut + 1 doublon
    df = noisy["calendrier_examens.xlsx"]
    df.loc[0, "Date"] = "11/01/2027"
    df.loc[5, "Date"] = "15-01-2027"
    df.loc[8, "Heure de début"] = "08h30"
    df.loc[10, "Statut des données"] = " simulée "
    df.loc[14, "Nom filière"] = None
    noisy["calendrier_examens.xlsx"] = pd.concat([df, df.iloc[[0]].copy()], ignore_index=True)

    # 7. notes.xlsx : erreurs de calcul simulées, valeurs manquantes, virgule décimale + 3 doublons + 2 lignes invalides
    df = noisy["notes.xlsx"]
    df["Note contrôle /20"] = df["Note contrôle /20"].astype(object)
    df["Note examen /20"] = df["Note examen /20"].astype(object)
    df["Note finale /20"] = df["Note finale /20"].astype(object)
    df.loc[0, "Note contrôle /20"] = str(df.loc[0, "Note contrôle /20"]).replace(".", ",")
    df.loc[3, "Note finale /20"] = 99.99  # erreur de saisie simulée
    df.loc[7, "Résultat"] = None
    df.loc[15, "Code filière"] = " mgsi "
    df.loc[140, "Note finale /20"] = None
    df.loc[200, "Résultat"] = "Validé ?"
    bad_notes = pd.DataFrame([
        {
            "ID note": "NOTE998",
            "ID étudiant": "ETU999",
            "Nom étudiant": "Étudiant Inexistant",
            "Code filière": "MGSI",
            "ID module": "MOD001",
            "Code module": "M231_1",
            "Note contrôle /20": 14.0,
            "Note examen /20": 15.0,
            "Note finale /20": 14.6,
            "Résultat": "Validé",
            "Source des données": "Bruit test orphelin",
        },
        {
            "ID note": "NOTE999",
            "ID étudiant": "ETU001",
            "Nom étudiant": "Mossi Ikrame",
            "Code filière": "MGSI",
            "ID module": "MOD001",
            "Code module": "M231_1",
            "Note contrôle /20": "ABS_ERR",
            "Note examen /20": None,
            "Note finale /20": None,
            "Résultat": None,
            "Source des données": "Bruit test corrompu",
        },
    ])
    noisy["notes.xlsx"] = pd.concat([df, df.iloc[[0, 100, 200]].copy(), bad_notes], ignore_index=True)

    return noisy


def main() -> None:
    RAW_DIR.mkdir(parents=True, exist_ok=True)
    clean_dfs = build_clean_dataframes()
    noisy_dfs = inject_realistic_noise(clean_dfs)

    sheet_map = {
        "etudiants.xlsx": "Étudiants",
        "professeurs.xlsx": "Professeurs",
        "modules_filieres.xlsx": "Modules_Filières",
        "horaires.xlsx": "Horaires",
        "calendrier_controles.xlsx": "Contrôles",
        "calendrier_examens.xlsx": "Examens",
        "notes.xlsx": "Notes",
    }

    for filename, df in noisy_dfs.items():
        save_formatted_excel(df, RAW_DIR / filename, sheet_name=sheet_map[filename])
        print(f"[RAW] {filename}: {len(df)} lignes générées -> {RAW_DIR / filename}")


if __name__ == "__main__":
    main()
