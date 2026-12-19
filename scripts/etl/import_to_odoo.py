# -*- coding: utf-8 -*-
"""Import des données nettoyées (data/cleaned/*.xlsx) dans Odoo via XML-RPC.

Étapes : filières -> professeurs (+ Contact + Employé) -> modules -> étudiants (+ Contact)
         -> horaires -> contrôles / examens (+ événements Calendrier) -> notes -> comptes (optionnel).

Le script est IDEMPOTENT (relançable sans doublons : recherche par code métier) et trace chaque ligne
dans data/quality_reports/import_log.csv (créée / mise à jour / rejetée + motif).

Exemples :
    python scripts/etl/import_to_odoo.py --dry-run                      # simulation complète, sans Odoo
    python scripts/etl/import_to_odoo.py                                # import réel (paramètres dans .env)
    python scripts/etl/import_to_odoo.py --create-users --default-password "Ensiasd@2026"
"""
import argparse
import csv
import os
import re
import sys
import xmlrpc.client
from collections import Counter
from datetime import datetime, timedelta
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parents[2]
CLEAN = ROOT / "data" / "cleaned"
LOG_PATH = ROOT / "data" / "quality_reports" / "import_log.csv"
MODULE = "ensiasd_academic_ai"
LOCAL_UTC_OFFSET = 1  # Maroc : UTC+1 (Odoo stocke les dates/heures en UTC)

STATUS_STUDENT = {
    "Confirmée (officielle - convocation)": "confirmed_official",
    "Confirmée (obligatoire)": "confirmed_mandatory",
    "Simulée (non officielle)": "simulated",
}
UNKNOWN = {"", "non précisé", "non précisé dans la source", "nan", "none"}


# ----------------------------------------------------------------------------- clients
class OdooRPC:
    def __init__(self, url, db, user, password):
        self.db, self.password = db, password
        self.common = xmlrpc.client.ServerProxy(f"{url}/xmlrpc/2/common", allow_none=True)
        self.models = xmlrpc.client.ServerProxy(f"{url}/xmlrpc/2/object", allow_none=True)
        self.uid = self.common.authenticate(db, user, password, {})
        if not self.uid:
            raise SystemExit("Authentification Odoo refusée : vérifiez ODOO_DB / ODOO_USER / ODOO_PASSWORD.")

    def call(self, model, method, *args, **kw):
        return self.models.execute_kw(self.db, self.uid, self.password, model, method, list(args), kw)

    def search(self, model, domain, limit=1):
        return self.call(model, "search", domain, limit=limit)

    def create(self, model, vals):
        return self.call(model, "create", vals)

    def write(self, model, rid, vals):
        return self.call(model, "write", [rid], vals)

    def fields(self, model):
        return self.call(model, "fields_get", attributes=["type"])

    def xmlid(self, module, name):
        r = self.call("ir.model.data", "search_read", [("module", "=", module), ("name", "=", name)], fields=["res_id"], limit=1)
        return r[0]["res_id"] if r else None


class DryRun:
    """Simule Odoo en mémoire : permet de tester le mapping et les relations sans serveur."""
    def __init__(self):
        self.store, self.seq = {}, 0

    def search(self, model, domain, limit=1):
        out = []
        for rid, rec in self.store.get(model, {}).items():
            if all(rec.get(f) == v for f, op, v in domain if op == "="):
                out.append(rid)
        return out[:limit]

    def create(self, model, vals):
        self.seq += 1
        self.store.setdefault(model, {})[self.seq] = dict(vals)
        return self.seq

    def write(self, model, rid, vals):
        self.store[model][rid].update(vals)
        return True

    def fields(self, model):
        return {"group_ids": {}}

    def xmlid(self, module, name):
        return 1000 + abs(hash(name)) % 1000


# ----------------------------------------------------------------------------- utilitaires
def clean(v):
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return ""
    return str(v).strip()


def is_unknown(v):
    return clean(v).lower() in UNKNOWN


def hhmm(v):
    s = clean(v)
    m = re.search(r"(\d{1,2})[:hH](\d{2})", s)
    return f"{int(m.group(1)):02d}:{m.group(2)}" if m else s


def to_utc(date_value, hhmm_value):
    d = pd.to_datetime(date_value).date()
    h, m = map(int, hhmm(hhmm_value).split(":"))
    return (datetime(d.year, d.month, d.day, h, m) - timedelta(hours=LOCAL_UTC_OFFSET)).strftime("%Y-%m-%d %H:%M:%S")


class Importer:
    def __init__(self, client, dry_run=False, with_calendar=True):
        self.c, self.dry, self.with_calendar = client, dry_run, with_calendar
        self.log = []
        self.ids = {k: {} for k in ("filiere", "prof", "module", "student", "partner_student", "user_prof", "user_student")}

    # -- journal
    def trace(self, source, row, key, action, detail=""):
        self.log.append({"fichier": source, "ligne_excel": row, "cle": key, "action": action, "detail": detail})

    def upsert(self, model, domain, vals, source, row, key):
        found = self.c.search(model, domain)
        if found:
            self.c.write(model, found[0], vals)
            self.trace(source, row, key, "mise à jour")
            return found[0]
        rid = self.c.create(model, vals)
        self.trace(source, row, key, "créé")
        return rid

    def read(self, name):
        return pd.read_excel(CLEAN / name, dtype=object)

    def run_rows(self, df, source, fn, keycol):
        for i, rec in df.iterrows():
            try:
                fn(rec)
            except Exception as exc:  # noqa: BLE001
                self.trace(source, i + 2, clean(rec.get(keycol)), "REJETÉE", str(exc)[:250])

    # -- 1. filières
    def filieres(self):
        found = {}
        for name in ("modules_filieres.xlsx", "etudiants.xlsx"):
            df = self.read(name)
            for code, label in zip(df["Code filière"], df["Nom de la filière"]):
                if clean(code) and clean(label):
                    found[clean(code)] = clean(label)
        for code, label in found.items():
            self.ids["filiere"][code] = self.upsert(
                "ensiasd.filiere", [("code", "=", code)],
                {"code": code, "name": label, "academic_year": "2026-2027", "semester": "S3", "session": "Automne"},
                "filieres", "-", code)

    # -- 2. professeurs
    def professeurs(self):
        def one(r):
            code = clean(r["ID professeur"])
            if not code:
                raise ValueError("ID professeur manquant")
            email, phone, name = clean(r["Email fictif"]), clean(r["Téléphone fictif"]), clean(r["Nom complet"])
            partner = self.upsert("res.partner", [("email", "=", email)], {"name": name, "email": email, "phone": phone, "function": "Professeur"}, "professeurs", "-", f"{code}/contact")
            emp = self.upsert("hr.employee", [("work_email", "=", email)], {"name": name, "work_email": email, "work_phone": phone, "job_title": "Professeur"}, "professeurs", "-", f"{code}/employé")
            fil = [self.ids["filiere"][f.strip()] for f in clean(r["Filière(s)"]).split(",") if f.strip() in self.ids["filiere"]]
            self.ids["prof"][code] = self.upsert(
                "ensiasd.professor", [("prof_code", "=", code)],
                {"prof_code": code, "name": name, "last_name": clean(r["Nom"]), "first_name": clean(r["Prénom"]),
                 "email": email, "phone": phone, "partner_id": partner, "employee_id": emp, "filiere_ids": [(6, 0, fil)]},
                "professeurs", r.name + 2, code)
        self.run_rows(self.read("professeurs.xlsx"), "professeurs", one, "ID professeur")

    # -- 3. modules
    def modules(self):
        def one(r):
            code = clean(r["ID module"])
            prof = self.ids["prof"].get(clean(r["ID professeur responsable"]))
            fil = self.ids["filiere"].get(clean(r["Code filière"]))
            if not prof:
                raise ValueError(f"professeur responsable introuvable ({clean(r['ID professeur responsable'])})")
            if not fil:
                raise ValueError(f"filière introuvable ({clean(r['Code filière'])})")
            self.ids["module"][code] = self.upsert(
                "ensiasd.module", [("module_code_id", "=", code)],
                {"module_code_id": code, "official_code": clean(r["Code module"]), "name": clean(r["Nom du module"]),
                 "filiere_id": fil, "professor_id": prof},
                "modules_filieres", r.name + 2, code)
        self.run_rows(self.read("modules_filieres.xlsx"), "modules_filieres", one, "ID module")

    # -- 4. étudiants
    def etudiants(self):
        def one(r):
            code = clean(r["ID étudiant"])
            fil = self.ids["filiere"].get(clean(r["Code filière"]))
            if not code or not fil:
                raise ValueError("ID étudiant ou filière invalide")
            email, phone, name = clean(r["Email"]), clean(r["Téléphone"]), clean(r["Nom complet"])
            partner = self.upsert("res.partner", [("email", "=", email)], {"name": name, "email": email, "phone": phone}, "etudiants", "-", f"{code}/contact")
            self.ids["partner_student"][code] = partner
            self.ids["student"][code] = self.upsert(
                "ensiasd.student", [("student_code", "=", code)],
                {"student_code": code, "name": name, "last_name": clean(r["Nom"]), "first_name": clean(r["Prénom"]),
                 "partner_id": partner, "filiere_id": fil, "academic_year": clean(r["Année universitaire"]) or "2026-2027",
                 "semester": clean(r["Semestre"]) or "S3",
                 "assignment_status": STATUS_STUDENT.get(clean(r["Statut affectation"]), "simulated")},
                "etudiants", r.name + 2, code)
        self.run_rows(self.read("etudiants.xlsx"), "etudiants", one, "ID étudiant")

    # -- 5. horaires
    def horaires(self):
        def one(r):
            code = clean(r["ID horaire"])
            mod, prof = self.ids["module"].get(clean(r["ID module"])), self.ids["prof"].get(clean(r["ID professeur"]))
            if not mod or not prof:
                raise ValueError(f"clé étrangère introuvable (module={clean(r['ID module'])}, prof={clean(r['ID professeur'])})")
            self.upsert(
                "ensiasd.schedule", [("schedule_code", "=", code)],
                {"schedule_code": code, "module_id": mod, "professor_id": prof, "day_of_week": clean(r["Jour"]),
                 "start_time": hhmm(r["Heure de début"]), "end_time": hhmm(r["Heure de fin"]),
                 "session_type": clean(r["Type de séance"]), "student_group": clean(r["Groupe"]) or "Tous",
                 "room": clean(r["Salle"]), "academic_year": clean(r["Année universitaire"]) or "2026-2027",
                 "semester": clean(r["Semestre"]) or "S3"},
                "horaires", r.name + 2, code)
        self.run_rows(self.read("horaires.xlsx"), "horaires", one, "ID horaire")

    # -- 6. contrôles et examens
    def _assessment(self, r, kind, source):
        code = clean(r["ID contrôle"] if kind == "control" else r["ID examen"])
        mod_xid = clean(r["ID module"])
        mod = self.ids["module"].get(mod_xid)
        if not mod:
            raise ValueError(f"module introuvable ({mod_xid})")
        src = clean(r["Source des données"])
        if kind == "exam":
            status = "simulated"
        else:
            status = "official_individual" if "individuelle" in src.lower() else "official_general"
        # Mapping : responsable « Non précisé » -> responsable du module ; surveillant « Non précisé » -> vide
        resp_col = "ID professeur responsable" if kind == "control" else None
        resp = None
        if resp_col and not is_unknown(r[resp_col]):
            resp = self.ids["prof"].get(clean(r[resp_col]))
        if not resp:
            resp = self.c.store["ensiasd.module"][mod]["professor_id"] if self.dry else self.c.call("ensiasd.module", "read", [mod], fields=["professor_id"])[0]["professor_id"][0]
        sup = None if is_unknown(r["ID professeur surveillant"]) else self.ids["prof"].get(clean(r["ID professeur surveillant"]))
        date = pd.to_datetime(r["Date"]).strftime("%Y-%m-%d")
        vals = {"assessment_code": code, "assessment_type": kind, "module_id": mod, "date": date,
                "start_time": hhmm(r["Heure de début"]), "end_time": hhmm(r["Heure de fin"]), "room": clean(r["Salle"]),
                "responsible_professor_id": resp, "supervisor_professor_id": sup, "data_status": status, "source_note": src}
        if self.with_calendar:
            label = f"{'CC' if kind == 'control' else 'Examen'} {clean(r['Code module'])} {clean(r['Nom du module']) if kind == 'control' else ''}".strip()
            ev = self.upsert("calendar.event", [("name", "=", f"[{code}] {label}")],
                             {"name": f"[{code}] {label}", "start": to_utc(date, r["Heure de début"]), "stop": to_utc(date, r["Heure de fin"]),
                              "location": clean(r["Salle"])}, source, r.name + 2, f"{code}/calendrier")
            vals["calendar_event_id"] = ev
        self.upsert("ensiasd.assessment", [("assessment_code", "=", code)], vals, source, r.name + 2, code)

    def evaluations(self):
        self.run_rows(self.read("calendrier_controles.xlsx"), "calendrier_controles", lambda r: self._assessment(r, "control", "calendrier_controles"), "ID contrôle")
        self.run_rows(self.read("calendrier_examens.xlsx"), "calendrier_examens", lambda r: self._assessment(r, "exam", "calendrier_examens"), "ID examen")

    # -- 7. notes
    def notes(self):
        student_fil, module_fil = {}, {}
        for _, r in self.read("etudiants.xlsx").iterrows():
            student_fil[clean(r["ID étudiant"])] = clean(r["Code filière"])
        for _, r in self.read("modules_filieres.xlsx").iterrows():
            module_fil[clean(r["ID module"])] = clean(r["Code filière"])

        def one(r):
            code, st, mo = clean(r["ID note"]), clean(r["ID étudiant"]), clean(r["ID module"])
            if st not in self.ids["student"] or mo not in self.ids["module"]:
                raise ValueError(f"étudiant ou module introuvable ({st}, {mo})")
            if student_fil.get(st) != module_fil.get(mo):
                raise ValueError(f"module {mo} ({module_fil.get(mo)}) incompatible avec la filière de {st} ({student_fil.get(st)})")
            cc, ex = float(r["Note contrôle /20"]), float(r["Note examen /20"])
            if not (0 <= cc <= 20 and 0 <= ex <= 20):
                raise ValueError("note hors intervalle 0-20")
            expected = round(cc * 0.4 + ex * 0.6, 2)
            gap = abs(expected - float(r["Note finale /20"]))
            self.upsert("ensiasd.grade", [("grade_code", "=", code)],
                        {"grade_code": code, "student_id": self.ids["student"][st], "module_id": self.ids["module"][mo],
                         "control_score": cc, "exam_score": ex, "data_status": "simulated"},
                        "notes", r.name + 2, code)
            if gap > 0.011:
                self.trace("notes", r.name + 2, code, "CONTRÔLE", f"note finale source {r['Note finale /20']} != recalculée {expected} (Odoo recalcule 40/60)")
        self.run_rows(self.read("notes.xlsx"), "notes", one, "ID note")

    # -- 8. comptes utilisateurs (optionnel)
    def users(self, password):
        fields = self.c.fields("res.users")
        gfield = "group_ids" if "group_ids" in fields else "groups_id"
        gid = {k: self.c.xmlid(MODULE, f"group_ensiasd_{k}") for k in ("student", "professor")}
        creds = []
        for kind, partner_src, model in (("professor", None, "ensiasd.professor"), ("student", self.ids["partner_student"], "ensiasd.student")):
            codes = self.ids["prof"] if kind == "professor" else self.ids["student"]
            for code, rid in codes.items():
                try:
                    if self.dry:
                        rec = self.c.store[model][rid]
                        email, name = rec.get("email") or self.c.store["res.partner"][rec["partner_id"]]["email"], rec["name"]
                    else:
                        rec = self.c.call(model, "read", [rid], fields=["name", "email"])[0]
                        email, name = rec["email"], rec["name"]
                    uid = self.upsert("res.users", [("login", "=", email)],
                                      {"name": name, "login": email, "password": password, gfield: [(4, gid[kind])]},
                                      "comptes", "-", f"{code}/{kind}")
                    self.c.write(model, rid, {"user_id": uid})
                    creds.append({"role": kind, "code": code, "login": email})
                except Exception as exc:  # noqa: BLE001
                    self.trace("comptes", "-", code, "REJETÉE", str(exc)[:250])
        if not self.dry:
            out = ROOT / "data" / "quality_reports" / "comptes_crees.csv"
            pd.DataFrame(creds).to_csv(out, index=False, encoding="utf-8-sig", sep=";")

    def save_log(self):
        LOG_PATH.parent.mkdir(parents=True, exist_ok=True)
        path = LOG_PATH.with_name("import_log_dryrun.csv") if self.dry else LOG_PATH
        with open(path, "w", newline="", encoding="utf-8-sig") as f:
            w = csv.DictWriter(f, fieldnames=["fichier", "ligne_excel", "cle", "action", "detail"], delimiter=";")
            w.writeheader()
            w.writerows(self.log)
        return Counter((l["fichier"], l["action"]) for l in self.log)


def load_env():
    env = ROOT / ".env"
    if env.exists():
        for line in env.read_text(encoding="utf-8").splitlines():
            if "=" in line and not line.strip().startswith("#"):
                k, v = line.split("=", 1)
                os.environ.setdefault(k.strip(), v.strip().strip('"').strip("'"))


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--dry-run", action="store_true", help="simulation sans connexion à Odoo")
    ap.add_argument("--no-calendar", action="store_true", help="ne pas créer d'événements Calendrier")
    ap.add_argument("--create-users", action="store_true", help="créer un compte par professeur et par étudiant")
    ap.add_argument("--default-password", default=os.environ.get("ENSIASD_DEFAULT_PASSWORD", ""))
    a = ap.parse_args()
    load_env()
    if a.dry_run:
        client = DryRun()
    else:
        client = OdooRPC(os.environ.get("ODOO_URL", "http://localhost:8069"), os.environ.get("ODOO_DB", "ensiasd_erp"),
                         os.environ.get("ODOO_USER", "admin"), os.environ.get("ODOO_PASSWORD", ""))
    imp = Importer(client, dry_run=a.dry_run, with_calendar=not a.no_calendar)
    for step in (imp.filieres, imp.professeurs, imp.modules, imp.etudiants, imp.horaires, imp.evaluations, imp.notes):
        step()
    if a.create_users:
        if not a.default_password:
            sys.exit("--create-users nécessite --default-password (ou ENSIASD_DEFAULT_PASSWORD).")
        imp.users(a.default_password)
    summary = imp.save_log()
    print(("SIMULATION (dry-run)" if a.dry_run else "IMPORT RÉEL") + " terminé. Journal : " + str(LOG_PATH.with_name("import_log_dryrun.csv") if a.dry_run else LOG_PATH))
    for (src, act), n in sorted(summary.items()):
        print(f"  {src:22} {act:12} {n}")


if __name__ == "__main__":
    main()
