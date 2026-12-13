from contextlib import contextmanager
from pathlib import Path
import math
import sqlite3
import threading

import pandas as pd

import generer_bulletins as bulletins


ROOT = Path(__file__).resolve().parent
DATA_DIR = ROOT / "data"
DB_PATH = DATA_DIR / "ecole_local.db"
EXPORTS = ROOT / "exports"

TRIMESTRES = ["1er Trimestre", "2eme Trimestre", "3eme Trimestre"]


_INITIALIZED_DB_PATH = None
_INIT_LOCK = threading.Lock()


def connect():
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(DB_PATH, timeout=10)
    conn.execute("PRAGMA foreign_keys = ON")
    conn.execute("PRAGMA busy_timeout = 10000")
    conn.execute("PRAGMA synchronous = FULL")
    conn.row_factory = sqlite3.Row
    return conn


@contextmanager
def connection():
    conn = connect()
    try:
        yield conn
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


def init_db():
    global _INITIALIZED_DB_PATH
    db_path = Path(DB_PATH).resolve()
    with _INIT_LOCK:
        if _INITIALIZED_DB_PATH == db_path and db_path.exists():
            return
        with connection() as conn:
            conn.execute("PRAGMA journal_mode=WAL")
            conn.execute("PRAGMA synchronous=FULL")
            conn.executescript(
                """
                CREATE TABLE IF NOT EXISTS students (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    classe TEXT NOT NULL,
                    nom_prenom TEXT NOT NULL,
                    sexe TEXT,
                    age TEXT,
                    scolarite TEXT,
                    photo TEXT,
                    created_at TEXT DEFAULT CURRENT_TIMESTAMP,
                    updated_at TEXT DEFAULT CURRENT_TIMESTAMP,
                    UNIQUE(classe, nom_prenom)
                );

                CREATE TABLE IF NOT EXISTS grades (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    student_id INTEGER NOT NULL,
                    trimestre TEXT NOT NULL,
                    matiere TEXT NOT NULL,
                    note TEXT,
                    FOREIGN KEY(student_id) REFERENCES students(id) ON DELETE CASCADE,
                    UNIQUE(student_id, trimestre, matiere)
                );
                """
            )
            # Keep previously imported grades readable after correcting this header.
            conn.execute(
                """
                DELETE FROM grades
                WHERE matiere = ? AND EXISTS (
                    SELECT 1 FROM grades AS corrected
                    WHERE corrected.student_id = grades.student_id
                      AND corrected.trimestre = grades.trimestre
                      AND corrected.matiere = ?
                )
                """,
                ("Exercices d'obsevation", "Exercices d'observation"),
            )
            conn.execute(
                "UPDATE grades SET matiere = ? WHERE matiere = ?",
                ("Exercices d'observation", "Exercices d'obsevation"),
            )
        _INITIALIZED_DB_PATH = db_path


def _row_to_dict(row):
    return dict(row) if row is not None else None


def classes():
    init_db()
    with connection() as conn:
        rows = conn.execute("SELECT DISTINCT classe FROM students ORDER BY classe").fetchall()
    return [row["classe"] for row in rows]


def students(classe=None):
    init_db()
    query = "SELECT * FROM students"
    params = []
    if classe:
        query += " WHERE classe = ?"
        params.append(classe)
    query += " ORDER BY nom_prenom"
    with connection() as conn:
        return [_row_to_dict(row) for row in conn.execute(query, params).fetchall()]


def _optional_integer(value, label, minimum, maximum):
    text = "" if value is None else str(value).strip()
    if not text:
        return ""
    try:
        number = float(text.replace(",", "."))
    except ValueError as exc:
        raise bulletins.ValidationErreur(f"{label} doit être un nombre entier.") from exc
    if not math.isfinite(number) or not number.is_integer() or not minimum <= number <= maximum:
        raise bulletins.ValidationErreur(f"{label} doit être compris entre {minimum} et {maximum}.")
    return str(int(number))


def save_student(data):
    init_db()
    classe = str(data.get("classe") or "").strip()
    nom = str(data.get("nom_prenom") or "").strip()
    if not classe:
        raise bulletins.ValidationErreur("La classe est obligatoire.")
    if not nom:
        raise bulletins.ValidationErreur("Le nom et prénom sont obligatoires.")
    if len(classe) > 100 or len(nom) > 200:
        raise bulletins.ValidationErreur("La classe ou le nom dépasse la longueur maximale autorisée.")
    bulletins.profil_matiere_pour_classe(classe)

    sexe = str(data.get("sexe") or "").strip().upper()
    if sexe not in {"", "F", "M"}:
        raise bulletins.ValidationErreur("Le sexe doit être F ou M.")
    photo = str(data.get("photo") or "").strip()
    if len(photo) > 500:
        raise bulletins.ValidationErreur("Le chemin de la photo est trop long.")
    values = {
        "classe": classe,
        "nom_prenom": nom,
        "sexe": sexe,
        "age": _optional_integer(data.get("age"), "L'âge", 3, 30),
        "scolarite": _optional_integer(data.get("scolarite"), "La scolarité", 0, 20),
        "photo": photo,
    }
    raw_student_id = data.get("id")
    with connection() as conn:
        if raw_student_id not in (None, ""):
            try:
                student_id = int(raw_student_id)
            except (TypeError, ValueError) as exc:
                raise bulletins.ValidationErreur("Identifiant d'élève invalide.") from exc
            if student_id <= 0:
                raise bulletins.ValidationErreur("Identifiant d'élève invalide.")
            cursor = conn.execute(
                """
                UPDATE students
                SET classe = :classe, nom_prenom = :nom_prenom, sexe = :sexe,
                    age = :age, scolarite = :scolarite, photo = :photo,
                    updated_at = CURRENT_TIMESTAMP
                WHERE id = :id
                """,
                {**values, "id": student_id},
            )
            if cursor.rowcount == 0:
                raise bulletins.ValidationErreur("Élève introuvable.")
            row = conn.execute("SELECT * FROM students WHERE id = ?", (student_id,)).fetchone()
        else:
            conn.execute(
                """
                INSERT INTO students(classe, nom_prenom, sexe, age, scolarite, photo)
                VALUES(:classe, :nom_prenom, :sexe, :age, :scolarite, :photo)
                ON CONFLICT(classe, nom_prenom) DO UPDATE SET
                    sexe = excluded.sexe,
                    age = excluded.age,
                    scolarite = excluded.scolarite,
                    photo = excluded.photo,
                    updated_at = CURRENT_TIMESTAMP
                """,
                values,
            )
            row = conn.execute(
                "SELECT * FROM students WHERE classe = ? AND nom_prenom = ?",
                (classe, nom),
            ).fetchone()
    return _row_to_dict(row)


def delete_student(student_id):
    init_db()
    try:
        student_id = int(student_id)
    except (TypeError, ValueError) as exc:
        raise bulletins.ValidationErreur("Identifiant d'élève invalide.") from exc
    if student_id <= 0:
        raise bulletins.ValidationErreur("Identifiant d'élève invalide.")
    with connection() as conn:
        cursor = conn.execute("DELETE FROM students WHERE id = ?", (student_id,))
        if cursor.rowcount == 0:
            raise bulletins.ValidationErreur("Élève introuvable.")
    return {"deleted": True}


def import_excel(fichier_excel, selections, classe):
    init_db()
    if not isinstance(selections, dict):
        raise bulletins.ValidationErreur("Sélection des feuilles invalide.")
    classe = str(classe or "").replace("CLASSE DE ", "").strip() or "Classe"
    if len(classe) > 100:
        raise bulletins.ValidationErreur("Le nom de classe est trop long.")
    profil_classe = bulletins.profil_matiere_pour_classe(classe)
    matieres_classe = bulletins.matieres_pour_classe(classe)
    imported_students = set()
    imported_notes = 0

    with connection() as conn:
        for trimestre, feuille in selections.items():
            if not feuille:
                continue
            if trimestre not in TRIMESTRES:
                raise bulletins.ValidationErreur(f"Trimestre inconnu : {trimestre}.")
            df = bulletins.charger_notes(fichier_excel, feuille)
            correspondances, _ = bulletins.valider_donnees(df, profil=profil_classe)
            seen_names = set()
            sexe_col = bulletins.trouver_colonne(df.columns, bulletins.COLONNE_SEXE)
            age_col = bulletins.trouver_colonne(df.columns, bulletins.COLONNE_AGE)
            scolarite_col = bulletins.trouver_colonne(df.columns, bulletins.COLONNE_SCOLARITE)
            photo_col = correspondances.get(bulletins.COLONNE_PHOTO)

            for _, eleve in df.iterrows():
                nom = str(eleve[correspondances[bulletins.COLONNE_NOM]]).strip()
                if not nom or nom.lower() == "nan":
                    continue
                normalized_name = bulletins.normaliser_nom_colonne(nom)
                if normalized_name in seen_names:
                    raise bulletins.ValidationErreur(
                        f"Nom d'élève en double dans la feuille {feuille!r} : {nom}. "
                        "Ajoutez un identifiant unique pour distinguer les homonymes."
                    )
                seen_names.add(normalized_name)
                values = {
                    "classe": classe,
                    "nom_prenom": nom,
                    "sexe": "" if sexe_col is None or pd.isna(eleve.get(sexe_col, "")) else str(eleve.get(sexe_col, "")).strip(),
                    "age": "" if age_col is None or pd.isna(eleve.get(age_col, "")) else _optional_integer(eleve.get(age_col), "L'âge", 3, 30),
                    "scolarite": "" if scolarite_col is None or pd.isna(eleve.get(scolarite_col, "")) else _optional_integer(eleve.get(scolarite_col), "La scolarité", 0, 20),
                    "photo": "" if photo_col is None or pd.isna(eleve.get(photo_col, "")) else str(eleve.get(photo_col, "")).strip(),
                }
                conn.execute(
                    """
                    INSERT INTO students(classe, nom_prenom, sexe, age, scolarite, photo)
                    VALUES(:classe, :nom_prenom, :sexe, :age, :scolarite, :photo)
                    ON CONFLICT(classe, nom_prenom) DO UPDATE SET
                        sexe = excluded.sexe,
                        age = excluded.age,
                        scolarite = excluded.scolarite,
                        photo = excluded.photo,
                        updated_at = CURRENT_TIMESTAMP
                    """,
                    values,
                )
                student = conn.execute(
                    "SELECT id FROM students WHERE classe = ? AND nom_prenom = ?",
                    (classe, nom),
                ).fetchone()
                imported_students.add(student["id"])
                for matiere in matieres_classe:
                    source = correspondances[matiere["colonne"]]
                    note = eleve.get(source, "")
                    note_text = "" if pd.isna(note) else str(note).strip()
                    conn.execute(
                        """
                        INSERT INTO grades(student_id, trimestre, matiere, note)
                        VALUES(?, ?, ?, ?)
                        ON CONFLICT(student_id, trimestre, matiere) DO UPDATE SET note = excluded.note
                        """,
                        (student["id"], trimestre, matiere["colonne"], note_text),
                    )
                    imported_notes += 1
    return {"students": len(imported_students), "notes": imported_notes, "classe": classe}


def notes_for_class(classe, trimestre):
    init_db()
    matieres = bulletins.matieres_pour_classe(classe)
    eleves = students(classe)
    with connection() as conn:
        for eleve in eleves:
            rows = conn.execute(
                "SELECT matiere, note FROM grades WHERE student_id = ? AND trimestre = ?",
                (eleve["id"], trimestre),
            ).fetchall()
            notes = {row["matiere"]: row["note"] for row in rows}
            eleve["notes"] = {matiere["colonne"]: notes.get(matiere["colonne"], "") for matiere in matieres}
    return eleves


def _validated_note(value):
    text = "" if value is None else str(value).strip().replace(",", ".")
    if not text:
        return ""
    try:
        number = float(text)
    except ValueError as exc:
        raise bulletins.ValidationErreur(f"Note invalide : {value!r}.") from exc
    if not math.isfinite(number) or not 0 <= number <= 10:
        raise bulletins.ValidationErreur("Chaque note doit être comprise entre 0 et 10.")
    return f"{number:g}"


def save_notes(classe, trimestre, rows):
    init_db()
    classe = str(classe or "").strip()
    if not classe:
        raise bulletins.ValidationErreur("La classe est obligatoire.")
    if trimestre not in TRIMESTRES:
        raise bulletins.ValidationErreur("Trimestre invalide.")
    if not isinstance(rows, list):
        raise bulletins.ValidationErreur("Liste des notes invalide.")
    matieres = bulletins.matieres_pour_classe(classe)
    saved = 0
    with connection() as conn:
        for row in rows:
            if not isinstance(row, dict):
                raise bulletins.ValidationErreur("Ligne de notes invalide.")
            try:
                student_id = int(row.get("id") or 0)
            except (TypeError, ValueError) as exc:
                raise bulletins.ValidationErreur("Identifiant d'élève invalide.") from exc
            if student_id <= 0:
                continue
            exists = conn.execute(
                "SELECT id FROM students WHERE id = ? AND classe = ?",
                (student_id, classe),
            ).fetchone()
            if not exists:
                continue
            notes = row.get("notes", {})
            if not isinstance(notes, dict):
                raise bulletins.ValidationErreur("Notes invalides.")
            for matiere in matieres:
                note = _validated_note(notes.get(matiere["colonne"], ""))
                conn.execute(
                    """
                    INSERT INTO grades(student_id, trimestre, matiere, note)
                    VALUES(?, ?, ?, ?)
                    ON CONFLICT(student_id, trimestre, matiere) DO UPDATE SET note = excluded.note
                    """,
                    (student_id, trimestre, matiere["colonne"], note),
                )
                saved += 1
    return {"saved": saved}


def export_excel(classe):
    init_db()
    profil = bulletins.profil_matiere_pour_classe(classe)
    matieres = bulletins.matieres_pour_classe(classe)
    matiere_cols = [matiere["colonne"] for matiere in matieres]
    EXPORTS.mkdir(exist_ok=True)
    output = EXPORTS / f"{bulletins.slugifier(classe)}_base_notes.xlsx"
    all_students = students(classe)
    if not all_students:
        raise bulletins.ValidationErreur(f"Aucun élève inscrit pour la classe {classe}.")

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        for trimestre in TRIMESTRES:
            rows = []
            notes_rows = notes_for_class(classe, trimestre)
            notes_by_id = {item["id"]: item["notes"] for item in notes_rows}
            for index, eleve in enumerate(all_students, start=1):
                eleve_notes = notes_by_id.get(eleve["id"], {})
                row = {
                    "N°": index,
                    bulletins.COLONNE_NOM: eleve["nom_prenom"],
                    bulletins.COLONNE_SEXE: eleve.get("sexe", ""),
                    bulletins.COLONNE_AGE: eleve.get("age", ""),
                    bulletins.COLONNE_SCOLARITE: eleve.get("scolarite", ""),
                }
                numeric_notes = []
                for col in matiere_cols:
                    value = _validated_note(eleve_notes.get(col, ""))
                    row[col] = value
                    numeric_notes.append(pd.to_numeric(pd.Series([value]), errors="coerce").iloc[0])
                if not any(pd.notna(value) for value in numeric_notes):
                    row[bulletins.COLONNE_TOTAL] = None
                    row[bulletins.COLONNE_MOYENNE] = None
                    row[bulletins.COLONNE_RANG] = None
                    if profil == "CP2":
                        row[bulletins.COLONNE_OBSERVATION] = None
                else:
                    total = sum(0 if pd.isna(value) else float(value) for value in numeric_notes)
                    moyenne = total / len(matieres)
                    row[bulletins.COLONNE_TOTAL] = total
                    row[bulletins.COLONNE_MOYENNE] = moyenne
                    row[bulletins.COLONNE_RANG] = None
                    if profil == "CP2":
                        row[bulletins.COLONNE_OBSERVATION] = "Validé" if moyenne >= 5 else "Non validé"
                rows.append(row)

            df = pd.DataFrame(rows)
            df[bulletins.COLONNE_RANG] = df[bulletins.COLONNE_MOYENNE].rank(method="min", ascending=False).astype("Int64")
            columns = ["N°", bulletins.COLONNE_NOM, bulletins.COLONNE_SEXE, bulletins.COLONNE_AGE, bulletins.COLONNE_SCOLARITE]
            columns.extend(matiere_cols)
            columns.extend([bulletins.COLONNE_TOTAL, bulletins.COLONNE_MOYENNE, bulletins.COLONNE_RANG])
            if profil == "CP2":
                columns.append(bulletins.COLONNE_OBSERVATION)
            df[columns].to_excel(writer, sheet_name=trimestre, index=False)
    return output
