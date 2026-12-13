import json
import subprocess
import sys
import tempfile
import threading
import unittest
from email.message import Message
from io import BytesIO
from pathlib import Path
from urllib.error import HTTPError
from urllib.request import Request, urlopen

import pandas as pd

import generer_bulletins as bulletins
import school_db
import web_app


def creer_classeur(path):
    colonnes = [
        bulletins.COLONNE_NOM,
        bulletins.COLONNE_SEXE,
        bulletins.COLONNE_AGE,
        bulletins.COLONNE_SCOLARITE,
        *[matiere["colonne"] for matiere in bulletins.MATIERES],
        bulletins.COLONNE_TOTAL,
        bulletins.COLONNE_MOYENNE,
        bulletins.COLONNE_RANG,
        bulletins.COLONNE_OBSERVATION,
    ]
    effectifs = {
        "T1": [("Awa Traoré", 6), ("Boubacar Diallo", 7)],
        "T2": [("Awa Traoré", 7), ("Boubacar Diallo", 8)],
        "T3": [("Awa Traoré", 8)],
    }
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        for feuille, eleves in effectifs.items():
            rows = []
            for rang, (nom, note) in enumerate(eleves, start=1):
                row = {
                    bulletins.COLONNE_NOM: nom,
                    bulletins.COLONNE_SEXE: "F" if nom.startswith("Awa") else "M",
                    bulletins.COLONNE_AGE: 8,
                    bulletins.COLONNE_SCOLARITE: 0,
                    bulletins.COLONNE_TOTAL: note * len(bulletins.MATIERES),
                    bulletins.COLONNE_MOYENNE: note,
                    bulletins.COLONNE_RANG: rang,
                    bulletins.COLONNE_OBSERVATION: "Validé" if note >= 5 else "Non validé",
                }
                row.update({matiere["colonne"]: note for matiere in bulletins.MATIERES})
                rows.append(row)
            pd.DataFrame(rows, columns=colonnes).to_excel(writer, sheet_name=feuille, index=False)


CE1_SOURCE_HEADERS = [
    "Ecriture", "Dictée", "Vocabulaire", "Grammaire", "Conjugaison",
    "Expression écrie", "ECP", "Opération", "Problème", "Histoire",
    "Géographie", "Sciences", "Orthographe", "Dessin", "Anglais",
    "Lecture", "Récit/chant",
]


def creer_classeur_ce1(path):
    colonnes = ["N°", bulletins.COLONNE_NOM, *CE1_SOURCE_HEADERS,
                bulletins.COLONNE_TOTAL, bulletins.COLONNE_MOYENNE, bulletins.COLONNE_RANG]
    valeurs = {header: index % 10 + 1 for index, header in enumerate(CE1_SOURCE_HEADERS)}
    total = sum(valeurs.values())
    row = {
        "N°": 1,
        bulletins.COLONNE_NOM: "Awa CE1",
        **valeurs,
        bulletins.COLONNE_TOTAL: total,
        bulletins.COLONNE_MOYENNE: total / len(CE1_SOURCE_HEADERS),
        bulletins.COLONNE_RANG: 1,
    }
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        pd.DataFrame([row], columns=colonnes).to_excel(writer, sheet_name="T1", index=False)


class ExcelAndAnnualTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.root = Path(self.temp.name)
        self.workbook = self.root / "notes_test.xlsx"
        creer_classeur(self.workbook)

    def tearDown(self):
        self.temp.cleanup()

    def test_correct_spelling_and_legacy_header_are_accepted(self):
        old_header = "Exercices d'obsevation"
        self.assertEqual(
            bulletins.trouver_colonne([old_header], "Exercices d'observation"),
            old_header,
        )
        self.assertEqual(
            bulletins.trouver_colonne(["Exercices d'observation"], "Exercices d'observation"),
            "Exercices d'observation",
        )
        self.assertEqual(bulletins.trouver_colonne(["Expression écrite"], "Expression écrie"), "Expression écrite")
        self.assertEqual(bulletins.trouver_colonne(["Prblème"], "Problème"), "Prblème")
        self.assertEqual(bulletins.trouver_colonne(["Problème"], "Problème"), "Problème")

    def test_ce1_headers_validate_without_observation_and_use_17_subjects(self):
        workbook = self.root / "ce1.xlsx"
        creer_classeur_ce1(workbook)
        df = pd.read_excel(workbook, sheet_name="T1")

        correspondances, warnings = bulletins.valider_donnees(df)
        self.assertEqual(correspondances[bulletins.PROFIL_CORRESPONDANCES], "CE1")
        self.assertEqual(len(correspondances[bulletins.LISTE_MATIERES_CORRESPONDANCES]), 17)
        self.assertNotIn(bulletins.COLONNE_OBSERVATION, correspondances)
        self.assertEqual(warnings, [])
        self.assertEqual(correspondances["Écriture"], "Ecriture")
        self.assertEqual(correspondances["Expression écrie"], "Expression écrie")
        self.assertEqual(correspondances["Problème"], "Problème")
        self.assertEqual(df.loc[0, "ECP"], 7)
        self.assertEqual(df.loc[0, "Opération"], 8)
        self.assertEqual(df.loc[0, "Problème"], 9)

        self.assertEqual(len(bulletins.matieres_pour_classe("CE1 A")), 17)
        self.assertEqual(len(bulletins.matieres_pour_classe("CP2 A")), 11)
        with self.assertRaisesRegex(bulletins.ValidationErreur, "classe indiquée"):
            bulletins.verifier_profil_classe(correspondances, "CP2 A")

        df["ECP"] = df["ECP"].astype(float)
        df.loc[0, "ECP"] = 10.1
        with self.assertRaisesRegex(bulletins.ValidationErreur, "0-10"):
            bulletins.valider_donnees(df)

    def test_cp2_still_requires_its_observation_column(self):
        df = pd.read_excel(self.workbook, sheet_name="T1")
        with self.assertRaisesRegex(bulletins.ValidationErreur, "Observation"):
            bulletins.valider_donnees(df.drop(columns=[bulletins.COLONNE_OBSERVATION]))

    def test_ce1_pdf_generates_for_the_ce1_class(self):
        workbook = self.root / "ce1.xlsx"
        creer_classeur_ce1(workbook)
        result = bulletins.generer_bulletins(
            workbook, "T1", self.root / "ce1_output", classe="CE1 A"
        )
        self.assertTrue(Path(result["pdf_path"]).is_file())
        self.assertEqual(result["eleves"], 1)
        self.assertEqual(result["avertissements"], [])
        annual = bulletins.generer_bulletins_annuels(
            workbook, [("T1", "T1")], self.root / "annual_output", classe="CE1 A"
        )
        self.assertTrue(Path(annual["pdf_path"]).is_file())
        synoptic = bulletins.generer_tableau_synoptique(
            workbook, "T1", "PREMIER TRIMESTRE", self.root / "synoptic_output", classe="CE1 A"
        )
        self.assertTrue(Path(synoptic["pdf_path"]).is_file())
        with self.assertRaisesRegex(bulletins.ValidationErreur, "manquante pour CP2"):
            bulletins.generer_bulletins(
                workbook, "T1", self.root / "wrong_output", classe="CP2 A"
            )

    def test_proposal_uses_all_terms_and_keeps_students_absent_from_t3(self):
        selections = [("1er Trimestre", "T1"), ("2eme Trimestre", "T2"), ("3eme Trimestre", "T3")]
        bilan, warnings = bulletins._donnees_proposition(self.workbook, selections)
        rows = bilan.set_index("nom_complet")

        self.assertEqual(set(rows.index), {"Awa Traoré", "Boubacar Diallo"})
        self.assertAlmostEqual(float(rows.loc["Awa Traoré", "moyenne_generale"]), 7.0)
        self.assertTrue(pd.isna(rows.loc["Boubacar Diallo", "moyenne_generale"]))
        self.assertIn("moyenne_T3", bilan.columns)
        self.assertTrue(any("n'ont pas de moyenne" in warning for warning in warnings))

    def test_annual_decision_is_not_made_from_incomplete_terms(self):
        selections = [("T1", "T1"), ("T2", "T2"), ("T3", "T3")]
        bilan, _ = bulletins.construire_bilan_annuel(self.workbook, selections)
        rows = bilan.set_index("nom")

        self.assertAlmostEqual(float(rows.loc["Awa Traoré", "moyenne_annuelle"]), 7.0)
        self.assertTrue(pd.isna(rows.loc["Boubacar Diallo", "moyenne_annuelle"]))
        self.assertEqual(
            bulletins.decision_conseil_annuelle(rows.loc["Boubacar Diallo", "moyenne_annuelle"], "CP2 A"),
            "Décision à compléter",
        )

    def test_proposal_generates_without_a_machine_specific_template(self):
        if bulletins.Document is None:
            with self.assertRaisesRegex(bulletins.ValidationErreur, "génération Word est indisponible"):
                bulletins.generer_proposition_fin_annee(
                    self.workbook,
                    [("T1", "T1"), ("T2", "T2"), ("T3", "T3")],
                    self.root / "output",
                )
            return

        result = bulletins.generer_proposition_fin_annee(
            self.workbook,
            [("T1", "T1"), ("T2", "T2"), ("T3", "T3")],
            self.root / "output",
        )
        self.assertTrue(Path(result["docx_path"]).is_file())
        self.assertEqual(result["eleves"], 2)
        self.assertEqual(result["promus"], 1)
        self.assertEqual(result["redoublants"], 0)

    def test_import_rejects_ambiguous_duplicate_names(self):
        path = self.root / "duplicates.xlsx"
        creer_classeur(path)
        df = pd.read_excel(path, sheet_name="T1")
        duplicate = df.iloc[[0]].copy()
        duplicate[bulletins.COLONNE_NOM] = "Awa TRAORE"
        df = pd.concat([df, duplicate], ignore_index=True)
        with pd.ExcelWriter(path, engine="openpyxl") as writer:
            df.to_excel(writer, sheet_name="T1", index=False)
        with self.assertRaises(bulletins.ValidationErreur):
            bulletins.construire_bilan_annuel(path, [("T1", "T1")])


class DatabaseTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.old_data_dir = school_db.DATA_DIR
        self.old_db_path = school_db.DB_PATH
        self.old_initialized_path = school_db._INITIALIZED_DB_PATH
        school_db.DATA_DIR = Path(self.temp.name)
        school_db.DB_PATH = Path(self.temp.name) / "test_school.db"
        school_db._INITIALIZED_DB_PATH = None
        school_db.init_db()

    def tearDown(self):
        school_db.DATA_DIR = self.old_data_dir
        school_db.DB_PATH = self.old_db_path
        school_db._INITIALIZED_DB_PATH = self.old_initialized_path
        self.temp.cleanup()

    def test_notes_are_validated_and_zero_is_preserved(self):
        student = school_db.save_student({
            "classe": "CP2 A",
            "nom_prenom": "Élève test",
            "scolarite": 0,
        })
        first = bulletins.MATIERES[0]["colonne"]
        result = school_db.save_notes("CP2 A", "1er Trimestre", [
            {"id": student["id"], "notes": {first: 0}},
        ])
        self.assertEqual(result["saved"], len(bulletins.MATIERES))
        self.assertEqual(school_db._validated_note(0), "0")
        self.assertEqual(school_db._optional_integer(0, "La scolarité", 0, 20), "0")
        with self.assertRaises(bulletins.ValidationErreur):
            school_db.save_notes("CP2 A", "1er Trimestre", [
                {"id": student["id"], "notes": {first: 10.1}},
            ])

    def test_delete_cascades_to_grades(self):
        student = school_db.save_student({"classe": "CP2 A", "nom_prenom": "À supprimer"})
        school_db.save_notes("CP2 A", "1er Trimestre", [{"id": student["id"], "notes": {}}])
        school_db.delete_student(student["id"])
        with school_db.connection() as conn:
            count = conn.execute("SELECT COUNT(*) FROM grades WHERE student_id = ?", (student["id"],)).fetchone()[0]
        self.assertEqual(count, 0)

    def test_database_migrates_the_legacy_misspelled_subject_column(self):
        student = school_db.save_student({"classe": "CP2 A", "nom_prenom": "Élève migration"})
        with school_db.connection() as conn:
            conn.execute(
                "INSERT INTO grades(student_id, trimestre, matiere, note) VALUES(?, ?, ?, ?)",
                (student["id"], "1er Trimestre", "Exercices d'obsevation", "8"),
            )
        school_db._INITIALIZED_DB_PATH = None
        school_db.init_db()
        migrated = school_db.notes_for_class("CP2 A", "1er Trimestre")[0]["notes"]
        self.assertEqual(migrated[bulletins.MATIERES[0]["colonne"]], "8")

    def test_ce1_import_note_entry_and_export_keep_distinct_subjects(self):
        workbook = Path(self.temp.name) / "ce1_source.xlsx"
        export_dir = Path(self.temp.name) / "exports"
        old_exports = school_db.EXPORTS
        school_db.EXPORTS = export_dir
        try:
            creer_classeur_ce1(workbook)
            with self.assertRaisesRegex(bulletins.ValidationErreur, "manquante pour CP2"):
                school_db.import_excel(workbook, {"1er Trimestre": "T1"}, "CP2 A")
            result = school_db.import_excel(
                workbook, {"1er Trimestre": "T1"}, "CE1 A"
            )
            self.assertEqual(result["students"], 1)
            self.assertEqual(result["notes"], 17)

            imported = school_db.notes_for_class("CE1 A", "1er Trimestre")[0]
            self.assertEqual(imported["notes"]["ECP"], "7")
            self.assertEqual(imported["notes"]["Opération"], "8")
            self.assertEqual(imported["notes"]["Problème"], "9")
            edited_notes = dict(imported["notes"])
            edited_notes.update({"ECP": 3, "Opération": 6, "Problème": 4})
            saved = school_db.save_notes("CE1 A", "1er Trimestre", [{
                "id": imported["id"],
                "notes": edited_notes,
            }])
            self.assertEqual(saved["saved"], 17)
            saved_notes = school_db.notes_for_class("CE1 A", "1er Trimestre")[0]["notes"]
            self.assertEqual(saved_notes["ECP"], "3")
            self.assertEqual(saved_notes["Opération"], "6")
            self.assertEqual(saved_notes["Problème"], "4")

            exported = school_db.export_excel("CE1 A")
            exported_df = bulletins.charger_notes(exported, "1er Trimestre")
            _, warnings = bulletins.valider_donnees(exported_df)
            self.assertEqual(warnings, [])
            self.assertEqual(len([m for m in bulletins.MATIERES_CE1 if m["colonne"] in exported_df.columns]), 17)
            self.assertNotIn(bulletins.COLONNE_OBSERVATION, exported_df.columns)
            self.assertEqual(exported_df.loc[0, "ECP"], 3)
            self.assertEqual(exported_df.loc[0, "Opération"], 6)
            self.assertEqual(exported_df.loc[0, "Problème"], 4)
        finally:
            school_db.EXPORTS = old_exports

    def test_excel_import_and_export_round_trip(self):
        workbook = Path(self.temp.name) / "source.xlsx"
        export_dir = Path(self.temp.name) / "exports"
        old_exports = school_db.EXPORTS
        school_db.EXPORTS = export_dir
        try:
            creer_classeur(workbook)
            result = school_db.import_excel(
                workbook,
                {"1er Trimestre": "T1", "2eme Trimestre": "T2", "3eme Trimestre": "T3"},
                "CLASSE DE CP2 A",
            )
            self.assertEqual(result["students"], 2)
            self.assertEqual(result["notes"], 55)
            exported = school_db.export_excel("CP2 A")
            self.assertEqual(bulletins.lister_feuilles(exported), school_db.TRIMESTRES)
            exported_df = bulletins.charger_notes(exported, "1er Trimestre")
            _, warnings = bulletins.valider_donnees(exported_df)
            self.assertIn(bulletins.COLONNE_OBSERVATION, exported_df.columns)
            self.assertEqual(len(exported_df), 2)
            self.assertEqual(warnings, [])
        finally:
            school_db.EXPORTS = old_exports


class WebSafetyTests(unittest.TestCase):
    def test_trimester_buttons_use_exact_api_keys(self):
        for term in ("1er Trimestre", "2eme Trimestre", "3eme Trimestre"):
            self.assertIn(f"generate('trimester','{term}')", web_app.HTML)
            self.assertNotIn(f"generate('trimester',' {term}')", web_app.HTML)

    def test_web_app_loads_when_optional_docx_backend_is_blocked(self):
        script = r"""
import builtins
real_import = builtins.__import__
def block_docx(name, *args, **kwargs):
    if name == "docx" or name.startswith("docx."):
        raise ImportError("simulated blocked lxml extension")
    return real_import(name, *args, **kwargs)
builtins.__import__ = block_docx
import generer_bulletins as bulletins
import web_app
assert bulletins.Document is None
try:
    bulletins.generer_proposition_fin_annee("absent.xlsx", [], "out")
except bulletins.ValidationErreur as exc:
    assert "génération Word est indisponible" in str(exc)
else:
    raise AssertionError("expected a clear Word dependency error")
"""
        result = subprocess.run(
            [sys.executable, "-c", script],
            cwd=Path(__file__).resolve().parents[1],
            capture_output=True,
            text=True,
            check=False,
        )
        self.assertEqual(result.returncode, 0, result.stderr)

    def test_path_is_confined_to_an_explicit_root(self):
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            allowed = root / "safe.xlsx"
            allowed.write_bytes(b"test")
            self.assertEqual(
                web_app.safe_path(allowed, allowed_roots=(root,), suffixes={".xlsx"}),
                allowed.resolve(),
            )
            with self.assertRaises(bulletins.ValidationErreur):
                web_app.safe_path(allowed, allowed_roots=(root / "other",))

    def test_upload_accepts_a_workbook_and_uses_a_unique_safe_name(self):
        class UploadRequest:
            def __init__(self, content_type, body):
                self.headers = Message()
                self.headers["Content-Type"] = content_type
                self.body = body
                self.wfile = BytesIO()
                self.status = None

            def read_body(self, max_bytes):
                if len(self.body) > max_bytes:
                    raise AssertionError("test request exceeded upload limit")
                return self.body

            def send_response(self, status):
                self.status = status

            def send_header(self, _name, _value):
                pass

            def end_headers(self):
                pass

        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            workbook_path = root / "notes.xlsx"
            creer_classeur(workbook_path)
            boundary = "test-boundary-123"
            content_type = f"multipart/form-data; boundary={boundary}"
            body = (
                f"--{boundary}\r\n"
                'Content-Disposition: form-data; name="file"; filename="../notes.xlsx"\r\n'
                "Content-Type: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet\r\n\r\n"
            ).encode() + workbook_path.read_bytes() + f"\r\n--{boundary}--\r\n".encode()
            request = UploadRequest(content_type, body)
            old_uploads = web_app.UPLOADS
            web_app.UPLOADS = root / "uploads"
            try:
                web_app.Handler.upload(request)
            finally:
                web_app.UPLOADS = old_uploads

            payload = json.loads(request.wfile.getvalue().decode("utf-8"))
            self.assertEqual(request.status, 200)
            self.assertEqual(payload["sheets"], ["T1", "T2", "T3"])
            self.assertNotIn("..", payload["name"])
            self.assertTrue(Path(payload["path"]).is_file())


class HttpIntegrationTests(unittest.TestCase):
    def test_ce1_notes_api_loads_and_saves_the_selected_profile(self):
        server = web_app.ThreadingHTTPServer(("127.0.0.1", 0), web_app.Handler)
        thread = threading.Thread(target=server.serve_forever, daemon=True)
        thread.start()
        url = f"http://127.0.0.1:{server.server_port}"
        old_data_dir = school_db.DATA_DIR
        old_db_path = school_db.DB_PATH
        old_initialized_path = school_db._INITIALIZED_DB_PATH
        try:
            with tempfile.TemporaryDirectory() as temp:
                school_db.DATA_DIR = Path(temp)
                school_db.DB_PATH = Path(temp) / "api_test.db"
                school_db._INITIALIZED_DB_PATH = None
                school_db.init_db()
                student = school_db.save_student({"classe": "CE1 A", "nom_prenom": "Awa API"})

                with urlopen(f"{url}/api/notes?classe=CE1%20A&trimestre=1er%20Trimestre", timeout=10) as response:
                    loaded = json.loads(response.read().decode("utf-8"))
                self.assertEqual(len(loaded["students"][0]["notes"]), 17)

                notes = {matiere["colonne"]: index % 10 for index, matiere in enumerate(bulletins.MATIERES_CE1)}
                request = Request(
                    f"{url}/api/notes",
                    data=json.dumps({
                        "classe": "CE1 A",
                        "trimestre": "1er Trimestre",
                        "rows": [{"id": student["id"], "notes": notes}],
                    }).encode("utf-8"),
                    headers={"Content-Type": "application/json", "Origin": url},
                )
                with urlopen(request, timeout=10) as response:
                    saved = json.loads(response.read().decode("utf-8"))
                self.assertEqual(saved["saved"], 17)

                with urlopen(f"{url}/api/notes?classe=CE1%20A&trimestre=1er%20Trimestre", timeout=10) as response:
                    loaded_again = json.loads(response.read().decode("utf-8"))
                stored = loaded_again["students"][0]["notes"]
                self.assertEqual(stored["ECP"], "6")
                self.assertEqual(stored["Opération"], "7")
                self.assertEqual(stored["Problème"], "8")
        finally:
            school_db.DATA_DIR = old_data_dir
            school_db.DB_PATH = old_db_path
            school_db._INITIALIZED_DB_PATH = old_initialized_path
            server.shutdown()
            thread.join(timeout=5)
            server.server_close()

    def test_local_api_generates_t1_and_rejects_cross_origin_writes(self):
        server = web_app.ThreadingHTTPServer(("127.0.0.1", 0), web_app.Handler)
        thread = threading.Thread(target=server.serve_forever, daemon=True)
        thread.start()
        url = f"http://127.0.0.1:{server.server_port}"
        old_outputs = web_app.OUTPUTS
        try:
            for classe, expected_count in (("CP2 A", 11), ("CE1 A", 17)):
                with urlopen(f"{url}/api/config?classe={classe.replace(' ', '%20')}", timeout=10) as response:
                    config = json.loads(response.read().decode("utf-8"))
                self.assertEqual(len(config["matieres"]), expected_count)
            ce1_config = config["matieres"]
            self.assertIn("ECP", [matiere["colonne"] for matiere in ce1_config])
            self.assertIn("Opération", [matiere["colonne"] for matiere in ce1_config])
            self.assertIn("Problème", [matiere["colonne"] for matiere in ce1_config])

            with tempfile.TemporaryDirectory() as temp:
                output_dir = Path(temp) / "bulletins"
                web_app.OUTPUTS = output_dir
                with tempfile.NamedTemporaryFile(suffix=".xlsx", dir=web_app.ROOT, delete=False) as handle:
                    workbook_path = Path(handle.name)
                try:
                    creer_classeur(workbook_path)
                    payload = {
                        "kind": "trimester",
                        "term": "1er Trimestre",
                        "file": str(workbook_path),
                        "selections": {"1er Trimestre": "T1"},
                        "annee": "TEST",
                        "ceb": "TEST",
                        "ecole": "TEST",
                        "classe": "CP2 A",
                    }
                    request = Request(
                        f"{url}/api/generate",
                        data=json.dumps(payload).encode("utf-8"),
                        headers={"Content-Type": "application/json", "Origin": url},
                    )
                    with urlopen(request, timeout=10) as response:
                        result = json.loads(response.read().decode("utf-8"))
                    self.assertEqual(len(result["documents"]), 1)
                    self.assertEqual(result["documents"][0]["students"], 2)
                    self.assertTrue(next(output_dir.glob("bulletins_premier_trimestre.pdf")).is_file())

                    blocked = Request(
                        f"{url}/api/notes",
                        data=b"{}",
                        headers={"Content-Type": "application/json", "Origin": "https://evil.example"},
                    )
                    with self.assertRaises(HTTPError) as context:
                        urlopen(blocked, timeout=10)
                    self.assertEqual(context.exception.code, 403)
                finally:
                    workbook_path.unlink(missing_ok=True)
        finally:
            web_app.OUTPUTS = old_outputs
            server.shutdown()
            thread.join(timeout=5)
            server.server_close()


if __name__ == "__main__":
    unittest.main()
