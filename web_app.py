from email.parser import BytesParser
from email.policy import default as email_policy
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from io import BytesIO
from pathlib import Path
from urllib.parse import parse_qs, quote, urlparse
import ipaddress
import json
import mimetypes
import re
import threading
import traceback
import uuid
import webbrowser
import zipfile

import generer_bulletins as bulletins
import school_db


ROOT = Path(__file__).resolve().parent
UPLOADS = ROOT / "uploads"
OUTPUTS = ROOT / "bulletins"
MAX_UPLOAD_BYTES = 25 * 1024 * 1024
MAX_JSON_BYTES = 1024 * 1024
EXCEL_SUFFIXES = {".xls", ".xlsx"}


HTML = r"""<!doctype html>
<html lang="fr">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>Gestion scolaire</title>
  <style>
    :root {
      --ink: #1f2933;
      --muted: #667085;
      --line: #d9e2ec;
      --soft: #f4f7fb;
      --blue: #1f4e79;
      --blue-dark: #173b5c;
      --gold: #d9a441;
      --green: #168a53;
      --red: #c0392b;
      --white: #fff;
    }
    * { box-sizing: border-box; }
    body {
      margin: 0;
      font-family: "Segoe UI", Arial, sans-serif;
      color: var(--ink);
      background: #eef3f8;
    }
    header {
      background: var(--blue-dark);
      color: var(--white);
      padding: 18px 28px;
      border-bottom: 6px solid var(--gold);
    }
    header h1 { margin: 0; font-size: 24px; letter-spacing: 0; }
    header p { margin: 4px 0 0; color: #dbeafe; }
    main {
      width: min(1180px, calc(100% - 32px));
      margin: 18px auto 28px;
      display: grid;
      grid-template-columns: 330px 1fr;
      gap: 16px;
    }
    section, aside {
      background: var(--white);
      border: 1px solid var(--line);
      border-radius: 8px;
      padding: 16px;
    }
    h2 { margin: 0 0 12px; font-size: 17px; }
    label { display: block; font-size: 13px; font-weight: 650; margin: 11px 0 5px; }
    input, select {
      width: 100%;
      border: 1px solid var(--line);
      border-radius: 6px;
      padding: 9px 10px;
      font: inherit;
      background: #fff;
    }
    .drop {
      border: 2px dashed #9fb8d3;
      background: #f8fbff;
      border-radius: 8px;
      padding: 18px;
      text-align: center;
      cursor: pointer;
    }
    .drop strong { color: var(--blue); }
    .drop input { display: none; }
    .grid { display: grid; grid-template-columns: repeat(3, 1fr); gap: 12px; }
    .actions { display: grid; grid-template-columns: repeat(3, 1fr); gap: 10px; margin-top: 14px; }
    button {
      border: 0;
      border-radius: 6px;
      padding: 10px 12px;
      font-weight: 700;
      cursor: pointer;
      background: var(--blue);
      color: white;
    }
    button.secondary { background: #e7edf4; color: var(--blue-dark); }
    button.gold { background: var(--gold); color: #1f2933; }
    button.green { background: var(--green); }
    button:disabled { opacity: .55; cursor: not-allowed; }
    .status {
      margin-top: 12px;
      padding: 12px;
      background: var(--soft);
      border: 1px solid var(--line);
      border-radius: 8px;
      min-height: 84px;
      white-space: pre-wrap;
      font-family: Consolas, monospace;
      font-size: 13px;
    }
    .docs { margin-top: 12px; display: grid; gap: 8px; }
    .doc {
      display: flex;
      justify-content: space-between;
      gap: 10px;
      align-items: center;
      padding: 10px;
      border: 1px solid var(--line);
      border-radius: 8px;
      background: #fff;
    }
    .doc a { color: var(--blue); font-weight: 700; text-decoration: none; }
    .pill { color: var(--muted); font-size: 12px; }
    .tabs { display: flex; gap: 8px; margin-bottom: 12px; }
    .tab { background: #e7edf4; color: var(--blue-dark); }
    .tab.active { background: var(--blue-dark); color: white; }
    .panel { display: none; }
    .panel.active { display: block; }
    .row { display: grid; grid-template-columns: repeat(4, 1fr); gap: 10px; }
    .toolbar { display: flex; gap: 10px; flex-wrap: wrap; align-items: end; margin: 12px 0; }
    .toolbar > div { min-width: 180px; }
    .table-wrap { overflow: auto; border: 1px solid var(--line); border-radius: 8px; margin-top: 10px; }
    table { width: 100%; border-collapse: collapse; font-size: 13px; background: white; }
    th, td { border-bottom: 1px solid var(--line); padding: 8px; text-align: left; white-space: nowrap; }
    th { background: #f4f7fb; color: var(--blue-dark); position: sticky; top: 0; z-index: 1; }
    td input, td select { min-width: 74px; padding: 6px 7px; }
    td.name { min-width: 220px; font-weight: 650; }
    @media (max-width: 900px) {
      main { grid-template-columns: 1fr; }
      .grid, .actions, .row { grid-template-columns: 1fr; }
    }
  </style>
</head>
<body>
  <header>
    <h1>Gestion scolaire</h1>
    <p>Importer un fichier Excel, choisir les feuilles trimestrielles et générer les documents.</p>
  </header>
  <main>
    <aside>
      <h2>1. Fichier Excel</h2>
      <label class="drop" id="drop">
        <strong>Choisir ou déposer un fichier</strong><br>
        <span class="pill">.xlsx ou .xls</span>
        <input id="file" type="file" accept=".xlsx,.xls">
      </label>
      <div id="fileName" class="pill" style="margin-top:8px;">Aucun fichier chargé</div>

      <label>Année scolaire</label>
      <input id="annee" value="ANNEE SCOLAIRE 2025-2026">
      <label>CEB</label>
      <input id="ceb" value="CEB DE NAMISSIGUIMA">
      <label>École</label>
      <input id="ecole" value="ECOLE DE NAMISSIGUIMA B">
      <label>Classe</label>
      <input id="classe" value="CLASSE DE CP2 A">
    </aside>

    <section>
      <div class="tabs">
        <button class="tab active" data-panel="trim">Trimestres</button>
        <button class="tab" data-panel="annual">Annuel</button>
        <button class="tab" data-panel="proposal">Proposition</button>
        <button class="tab" data-panel="syn">Synoptiques</button>
        <button class="tab" data-panel="students">Élèves</button>
        <button class="tab" data-panel="grades">Notes</button>
      </div>

      <div class="grid">
        <div><label>Feuille T1</label><select id="1er Trimestre"></select></div>
        <div><label>Feuille T2</label><select id="2eme Trimestre"></select></div>
        <div><label>Feuille T3</label><select id="3eme Trimestre"></select></div>
      </div>

      <div id="trim" class="panel active">
        <h2>Bulletins trimestriels</h2>
        <div class="actions">
          <button onclick="generate('trimester','1er Trimestre')">Bulletins T1</button>
          <button onclick="generate('trimester','2eme Trimestre')">Bulletins T2</button>
          <button onclick="generate('trimester','3eme Trimestre')">Bulletins T3</button>
          <button class="gold" onclick="generate('all_trimesters')">Générer les 3 trimestres</button>
        </div>
      </div>

      <div id="annual" class="panel">
        <h2>Bulletin annuel</h2>
        <div class="actions">
          <button class="green" onclick="generate('annual')">Générer les bulletins annuels</button>
          <button class="gold" onclick="generate('proposal')">Proposition de fin d'année</button>
        </div>
      </div>

      <div id="proposal" class="panel">
        <h2>Proposition de fin d'année</h2>
        <p class="pill">Génère le document Word avec les feuilles sélectionnées pour les trois trimestres.</p>
        <div class="actions">
          <button class="gold" onclick="generate('proposal')">Générer la proposition</button>
        </div>
      </div>

      <div id="syn" class="panel">
        <h2>Tableaux synoptiques</h2>
        <div class="actions">
          <button class="secondary" onclick="generate('synoptic','1er Trimestre')">Synoptique T1</button>
          <button class="secondary" onclick="generate('synoptic','2eme Trimestre')">Synoptique T2</button>
          <button class="secondary" onclick="generate('synoptic','3eme Trimestre')">Synoptique T3</button>
        </div>
      </div>

      <div id="students" class="panel">
        <h2>Inscription des élèves</h2>
        <div class="actions">
          <button class="secondary" onclick="importToDb()">Importer le fichier dans la base</button>
          <button class="green" onclick="exportDbExcel()">Exporter la base vers Excel</button>
        </div>
        <input id="studentId" type="hidden">
        <div class="row">
          <div><label>Classe</label><input id="studentClasse" value="CP2 A"></div>
          <div><label>Nom & Prénom</label><input id="studentName" placeholder="Nom et prénom"></div>
          <div><label>Sexe</label><select id="studentSexe"><option></option><option>F</option><option>M</option></select></div>
          <div><label>Age</label><input id="studentAge" type="number" min="3" max="30"></div>
        </div>
        <div class="row">
          <div><label>Scolarité</label><input id="studentScolarite" type="number" min="0" max="20"></div>
          <div><label>Photo</label><input id="studentPhoto" placeholder="chemin de la photo"></div>
          <div style="display:flex;align-items:end;gap:6px;flex-wrap:wrap;">
            <button id="saveStudentButton" onclick="saveStudent()">Inscrire</button>
            <button id="cancelStudentEdit" class="secondary" onclick="resetStudentForm()" hidden>Annuler</button>
          </div>
          <div style="display:flex;align-items:end;"><button class="secondary" onclick="loadStudents()">Actualiser</button></div>
        </div>
        <div class="table-wrap">
          <table>
            <thead><tr><th>Nom & Prénom</th><th>Sexe</th><th>Age</th><th>Scolarité</th><th>Photo</th><th>Actions</th></tr></thead>
            <tbody id="studentsRows"></tbody>
          </table>
        </div>
      </div>

      <div id="grades" class="panel">
        <h2>Saisie des notes</h2>
        <div class="toolbar">
          <div><label>Classe</label><select id="gradeClasse"></select></div>
          <div><label>Trimestre</label><select id="gradeTrimester"><option>1er Trimestre</option><option>2eme Trimestre</option><option>3eme Trimestre</option></select></div>
          <button onclick="loadGrades()">Charger les notes</button>
          <button class="green" onclick="saveGrades()">Enregistrer les notes</button>
        </div>
        <div class="table-wrap">
          <table id="gradesTable">
            <thead id="gradesHead"></thead>
            <tbody id="gradesRows"></tbody>
          </table>
        </div>
      </div>

      <div id="status" class="status">Prêt.</div>
      <div style="display:flex;justify-content:space-between;align-items:center;margin-top:14px;gap:10px;">
        <h2 style="margin:0;">Documents générés</h2>
        <button class="secondary" onclick="loadDocuments()">Actualiser la liste</button>
      </div>
      <div class="pill" id="outputDir" style="margin-top:6px;"></div>
      <div id="docs" class="docs"></div>
    </section>
  </main>

  <script>
    let currentFile = "";
    let matieres = [];
    let matieresClasse = "";
    let loadedGradesClass = "";
    let loadedGradesTrimester = "";
    const names = {"1er Trimestre": "PREMIER TRIMESTRE", "2eme Trimestre": "DEUXIEME TRIMESTRE", "3eme Trimestre": "TROISIEME TRIMESTRE"};
    const statusBox = document.getElementById("status");
    const docs = document.getElementById("docs");
    const outputDir = document.getElementById("outputDir");
    initializeApp();

    document.querySelectorAll(".tab").forEach(btn => {
      btn.addEventListener("click", () => {
        document.querySelectorAll(".tab").forEach(b => b.classList.remove("active"));
        document.querySelectorAll(".panel").forEach(p => p.classList.remove("active"));
        btn.classList.add("active");
        document.getElementById(btn.dataset.panel).classList.add("active");
      });
    });

    document.getElementById("file").addEventListener("change", e => upload(e.target.files[0]));
    document.getElementById("studentClasse").addEventListener("change", loadStudents);
    document.getElementById("gradeClasse").addEventListener("change", loadGrades);
    document.getElementById("gradeTrimester").addEventListener("change", loadGrades);
    document.getElementById("drop").addEventListener("dragover", e => e.preventDefault());
    document.getElementById("drop").addEventListener("drop", e => {
      e.preventDefault();
      upload(e.dataTransfer.files[0]);
    });

    async function upload(file) {
      if (!file) return;
      statusBox.textContent = "Chargement du fichier...";
      const data = new FormData();
      data.append("file", file);
      const res = await fetch("/api/upload", {method: "POST", body: data});
      const json = await res.json();
      if (!res.ok) return showError(json.error);
      currentFile = json.path;
      document.getElementById("fileName").textContent = json.name;
      fillSheets(json.sheets);
      statusBox.textContent = "Feuilles détectées : " + json.sheets.join(", ");
    }

    async function initDefaultFile() {
      const res = await fetch("/api/default");
      const json = await res.json();
      if (!res.ok || !json.path) return;
      currentFile = json.path;
      document.getElementById("fileName").textContent = json.name + " (chargé automatiquement)";
      fillSheets(json.sheets);
      statusBox.textContent = "Fichier chargé automatiquement : " + json.name + "\nFeuilles détectées : " + json.sheets.join(", ");
    }

    async function initConfig(classe=classeSimple()) {
      const className = classe || "CP2 A";
      if (matieresClasse === className) return;
      const res = await fetch(`/api/config?classe=${encodeURIComponent(className)}`);
      const json = await res.json();
      if (!res.ok) throw new Error(json.error || "Configuration indisponible.");
      matieres = json.matieres || [];
      matieresClasse = className;
    }

    async function initializeApp() {
      try {
        await initConfig(classeSimple());
        await Promise.all([initDefaultFile(), loadClasses(), loadDocuments()]);
      } catch (error) {
        showError("Initialisation impossible : " + error.message);
      }
    }

    function fillSheets(sheets) {
      ["1er Trimestre","2eme Trimestre","3eme Trimestre"].forEach((id, index) => {
        const select = document.getElementById(id);
        select.innerHTML = "";
        sheets.forEach(s => {
          const opt = document.createElement("option");
          opt.value = s;
          opt.textContent = s;
          select.appendChild(opt);
        });
        if (sheets.length) select.value = sheets[Math.min(index, sheets.length - 1)];
      });
    }

    function payload(kind, term) {
      return {
        kind, term,
        file: currentFile,
        output: "bulletins",
        annee: document.getElementById("annee").value,
        ceb: document.getElementById("ceb").value,
        ecole: document.getElementById("ecole").value,
        classe: document.getElementById("classe").value,
        selections: {
          "1er Trimestre": document.getElementById("1er Trimestre").value,
          "2eme Trimestre": document.getElementById("2eme Trimestre").value,
          "3eme Trimestre": document.getElementById("3eme Trimestre").value
        }
      };
    }

    async function generate(kind, term="") {
      if (!currentFile) return showError("Importe d'abord un fichier Excel.");
      docs.innerHTML = "";
      statusBox.textContent = "Génération en cours...";
      try {
        const res = await fetch("/api/generate", {
          method: "POST",
          headers: {"Content-Type": "application/json"},
          body: JSON.stringify(payload(kind, term))
        });
        const json = await res.json();
        if (!res.ok) return showError(json.error);
        statusBox.textContent = json.message + (json.warnings.length ? "\n\nAvertissements:\n- " + json.warnings.join("\n- ") : "");
        await loadDocuments();
      } catch (error) {
        showError("Le serveur ne répond pas : " + error.message);
      }
    }

    function addDoc(doc) {
      const row = document.createElement("div");
      row.className = "doc";
      const info = document.createElement("div");
      const title = document.createElement("strong");
      title.textContent = doc.label || "Document";
      const detail = document.createElement("span");
      detail.className = "pill";
      detail.textContent = doc.pages ? `${doc.pages} page(s), ${doc.students || ""} élève(s)` : "Document disponible";
      info.append(title, document.createElement("br"), detail);

      const link = document.createElement("a");
      const url = new URL(doc.url || "/", window.location.href);
      if (url.origin !== window.location.origin) return;
      link.href = url.href;
      link.target = "_blank";
      link.rel = "noopener noreferrer";
      link.textContent = "Ouvrir";
      row.append(info, link);
      docs.appendChild(row);
    }

    async function loadDocuments() {
      const res = await fetch("/api/documents");
      const json = await res.json();
      docs.innerHTML = "";
      outputDir.textContent = json.output_dir ? "Dossier : " + json.output_dir : "";
      if (!json.documents.length) {
        docs.innerHTML = '<div class="pill">Aucun document généré pour le moment.</div>';
        return;
      }
      json.documents.forEach(addDoc);
    }

    function showError(message) {
      statusBox.textContent = "Erreur : " + message;
    }

    function classeSimple() {
      return document.getElementById("classe").value.replace("CLASSE DE ", "").trim() || "Classe";
    }

    async function loadClasses() {
      const res = await fetch("/api/classes");
      const json = await res.json();
      const select = document.getElementById("gradeClasse");
      const previousGradeClass = select.value;
      select.replaceChildren();
      const values = json.classes && json.classes.length ? json.classes : [classeSimple()];
      values.forEach(classe => {
        const opt = document.createElement("option");
        opt.value = classe;
        opt.textContent = classe;
        select.appendChild(opt);
      });
      if (values.includes(previousGradeClass)) select.value = previousGradeClass;
      const studentClass = document.getElementById("studentClasse");
      if (!values.includes(studentClass.value)) studentClass.value = values[0] || classeSimple();
      await loadStudents();
    }

    async function importToDb() {
      if (!currentFile) return showError("Importe d'abord un fichier Excel.");
      statusBox.textContent = "Import dans la base en cours...";
      const res = await fetch("/api/db/import", {
        method: "POST",
        headers: {"Content-Type": "application/json"},
        body: JSON.stringify(payload("db_import"))
      });
      const json = await res.json();
      if (!res.ok) return showError(json.error);
      statusBox.textContent = `${json.students} élève(s) et ${json.notes} note(s) importés dans la classe ${json.classe}.`;
      await loadClasses();
    }

    async function exportDbExcel() {
      const classe = document.getElementById("studentClasse").value || document.getElementById("gradeClasse").value || classeSimple();
      statusBox.textContent = "Export Excel depuis la base...";
      const res = await fetch("/api/db/export", {
        method: "POST",
        headers: {"Content-Type": "application/json"},
        body: JSON.stringify({classe})
      });
      const json = await res.json();
      if (!res.ok) return showError(json.error);
      currentFile = json.path;
      document.getElementById("fileName").textContent = json.name + " (exporté depuis la base)";
      fillSheets(json.sheets);
      statusBox.textContent = "Excel généré depuis la base : " + json.name + "\nVous pouvez maintenant générer les bulletins avec ce fichier.";
    }

    function resetStudentForm() {
      document.getElementById("studentId").value = "";
      document.getElementById("studentName").value = "";
      document.getElementById("studentSexe").value = "";
      document.getElementById("studentAge").value = "";
      document.getElementById("studentScolarite").value = "";
      document.getElementById("studentPhoto").value = "";
      document.getElementById("saveStudentButton").textContent = "Inscrire";
      document.getElementById("cancelStudentEdit").hidden = true;
    }

    function editStudent(eleve) {
      document.getElementById("studentId").value = eleve.id;
      document.getElementById("studentClasse").value = eleve.classe || "";
      document.getElementById("studentName").value = eleve.nom_prenom || "";
      document.getElementById("studentSexe").value = eleve.sexe || "";
      document.getElementById("studentAge").value = eleve.age || "";
      document.getElementById("studentScolarite").value = eleve.scolarite || "";
      document.getElementById("studentPhoto").value = eleve.photo || "";
      document.getElementById("saveStudentButton").textContent = "Enregistrer les modifications";
      document.getElementById("cancelStudentEdit").hidden = false;
      document.getElementById("studentName").focus();
    }

    async function saveStudent() {
      const data = {
        classe: document.getElementById("studentClasse").value.trim(),
        nom_prenom: document.getElementById("studentName").value.trim(),
        sexe: document.getElementById("studentSexe").value,
        age: document.getElementById("studentAge").value,
        scolarite: document.getElementById("studentScolarite").value,
        photo: document.getElementById("studentPhoto").value.trim()
      };
      const id = document.getElementById("studentId").value;
      if (id) data.id = Number(id);
      const res = await fetch("/api/students", {
        method: "POST",
        headers: {"Content-Type": "application/json"},
        body: JSON.stringify(data)
      });
      const json = await res.json();
      if (!res.ok) return showError(json.error);
      statusBox.textContent = "Élève enregistré : " + json.student.nom_prenom;
      resetStudentForm();
      await loadClasses();
    }

    async function deleteStudent(eleve) {
      if (!window.confirm(`Supprimer définitivement ${eleve.nom_prenom} et ses notes ?`)) return;
      const res = await fetch(`/api/students?id=${encodeURIComponent(eleve.id)}`, {method: "DELETE"});
      const json = await res.json();
      if (!res.ok) return showError(json.error);
      if (String(document.getElementById("studentId").value) === String(eleve.id)) resetStudentForm();
      statusBox.textContent = "Élève et notes supprimés.";
      await loadClasses();
    }

    async function loadStudents() {
      const classe = document.getElementById("studentClasse").value || classeSimple();
      const res = await fetch("/api/students?classe=" + encodeURIComponent(classe));
      const json = await res.json();
      if (!res.ok) return showError(json.error);
      const tbody = document.getElementById("studentsRows");
      tbody.replaceChildren();
      (json.students || []).forEach(eleve => {
        const tr = document.createElement("tr");
        [eleve.nom_prenom, eleve.sexe, eleve.age, eleve.scolarite, eleve.photo].forEach((value, index) => {
          const td = document.createElement("td");
          if (index === 0) td.className = "name";
          td.textContent = value == null ? "" : String(value);
          tr.appendChild(td);
        });
        const actions = document.createElement("td");
        const edit = document.createElement("button");
        edit.type = "button";
        edit.className = "secondary";
        edit.textContent = "Modifier";
        edit.addEventListener("click", () => editStudent(eleve));
        const remove = document.createElement("button");
        remove.type = "button";
        remove.className = "secondary";
        remove.textContent = "Supprimer";
        remove.addEventListener("click", () => deleteStudent(eleve));
        actions.append(edit, document.createTextNode(" "), remove);
        tr.appendChild(actions);
        tbody.appendChild(tr);
      });
    }

    async function loadGrades() {
      const classe = document.getElementById("gradeClasse").value || classeSimple();
      const trimestre = document.getElementById("gradeTrimester").value;
      try {
        await initConfig(classe);
      } catch (error) {
        return showError("Profil de matières indisponible : " + error.message);
      }
      const res = await fetch(`/api/notes?classe=${encodeURIComponent(classe)}&trimestre=${encodeURIComponent(trimestre)}`);
      const json = await res.json();
      if (!res.ok) return showError(json.error);
      const head = document.getElementById("gradesHead");
      const body = document.getElementById("gradesRows");
      const headerRow = document.createElement("tr");
      for (const label of ["Élève", ...matieres.map(m => m.libelle)]) {
        const th = document.createElement("th");
        th.textContent = label;
        headerRow.appendChild(th);
      }
      head.replaceChildren(headerRow);
      body.replaceChildren();
      (json.students || []).forEach(eleve => {
        const tr = document.createElement("tr");
        tr.dataset.id = eleve.id;
        const name = document.createElement("td");
        name.className = "name";
        name.textContent = eleve.nom_prenom || "";
        tr.appendChild(name);
        matieres.forEach(m => {
          const cell = document.createElement("td");
          const input = document.createElement("input");
          input.type = "number";
          input.step = "0.01";
          input.min = "0";
          input.max = "10";
          input.dataset.col = m.colonne;
          input.value = eleve.notes && eleve.notes[m.colonne] != null ? eleve.notes[m.colonne] : "";
          cell.appendChild(input);
          tr.appendChild(cell);
        });
        body.appendChild(tr);
      });
      loadedGradesClass = classe;
      loadedGradesTrimester = trimestre;
      statusBox.textContent = `${(json.students || []).length} élève(s) chargés pour ${classe}, ${trimestre}.`;
    }

    async function saveGrades() {
      const classe = document.getElementById("gradeClasse").value || classeSimple();
      const trimestre = document.getElementById("gradeTrimester").value;
      if (loadedGradesClass !== classe || loadedGradesTrimester !== trimestre) {
        await loadGrades();
        if (loadedGradesClass !== classe || loadedGradesTrimester !== trimestre) return;
        return showError("Les notes de cette classe/période viennent d'être chargées. Vérifiez-les avant d'enregistrer.");
      }
      const inputs = [...document.querySelectorAll("#gradesRows input[data-col]")];
      const invalid = inputs.find(input => input.value !== "" && (!Number.isFinite(Number(input.value)) || Number(input.value) < 0 || Number(input.value) > 10));
      if (invalid) return showError("Chaque note doit être comprise entre 0 et 10.");
      const rows = [...document.querySelectorAll("#gradesRows tr")].map(tr => {
        const notes = {};
        tr.querySelectorAll("input[data-col]").forEach(input => notes[input.dataset.col] = input.value);
        return {id: Number(tr.dataset.id), notes};
      });
      const res = await fetch("/api/notes", {
        method: "POST",
        headers: {"Content-Type": "application/json"},
        body: JSON.stringify({classe, trimestre, rows})
      });
      const json = await res.json();
      if (!res.ok) return showError(json.error);
      statusBox.textContent = `${json.saved} note(s) enregistrées pour ${classe}, ${trimestre}.`;
    }
  </script>
</body>
</html>"""


def json_response(handler, payload, status=200):
    body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
    handler.send_response(status)
    handler.send_header("Content-Type", "application/json; charset=utf-8")
    handler.send_header("Content-Length", str(len(body)))
    handler.end_headers()
    handler.wfile.write(body)


def safe_path(value, *, allowed_roots=(ROOT,), suffixes=None):
    if not isinstance(value, (str, Path)) or not str(value).strip():
        raise bulletins.ValidationErreur("Chemin de fichier manquant.")
    try:
        path = Path(value).expanduser().resolve(strict=True)
    except (OSError, RuntimeError) as exc:
        raise bulletins.ValidationErreur("Fichier introuvable.") from exc

    roots = [Path(root).resolve() for root in allowed_roots]
    if not any(path == root or root in path.parents for root in roots):
        raise bulletins.ValidationErreur("Chemin non autorisé.")
    if not path.is_file():
        raise bulletins.ValidationErreur("Le chemin indiqué n'est pas un fichier.")
    if suffixes and path.suffix.lower() not in suffixes:
        raise bulletins.ValidationErreur("Type de fichier non autorisé.")
    return path


def documents_existants():
    OUTPUTS.mkdir(exist_ok=True)
    documents = []
    files = list(OUTPUTS.glob("*.pdf")) + list(OUTPUTS.glob("*.docx"))
    for path in sorted(files, key=lambda p: p.stat().st_mtime, reverse=True):
        documents.append({
            "label": path.stem.replace("_", " ").title(),
            "students": "",
            "pages": "",
            "url": "/download?path=" + quote(str(path.resolve())),
        })
    return documents


class Handler(BaseHTTPRequestHandler):
    def end_headers(self):
        self.send_header("X-Content-Type-Options", "nosniff")
        self.send_header("X-Frame-Options", "DENY")
        self.send_header("Referrer-Policy", "same-origin")
        self.send_header("Cache-Control", "no-store")
        super().end_headers()

    @staticmethod
    def _is_loopback_name(hostname):
        if not hostname:
            return False
        if hostname.lower() == "localhost":
            return True
        try:
            return ipaddress.ip_address(hostname).is_loopback
        except ValueError:
            return False

    def _request_is_local_and_same_origin(self):
        try:
            if not ipaddress.ip_address(self.client_address[0]).is_loopback:
                return False
        except ValueError:
            return False

        host = self.headers.get("Host", "")
        hostname = urlparse("//" + host).hostname if host else ""
        if hostname and not self._is_loopback_name(hostname):
            return False

        origin = self.headers.get("Origin")
        if origin:
            parsed_origin = urlparse(origin)
            if parsed_origin.scheme != "http" or not self._is_loopback_name(parsed_origin.hostname):
                return False
            if parsed_origin.port not in (None, self.server.server_port):
                return False
        return True

    def _reject_untrusted_request(self):
        if self._request_is_local_and_same_origin():
            return False
        json_response(self, {"error": "Accès local uniquement."}, 403)
        return True

    def do_GET(self):
        if self._reject_untrusted_request():
            return
        parsed = urlparse(self.path)
        if parsed.path == "/":
            body = HTML.encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)
            return
        if parsed.path == "/api/documents":
            json_response(self, {"documents": documents_existants(), "output_dir": str(OUTPUTS.resolve())})
            return
        if parsed.path == "/api/default":
            self.default_file()
            return
        if parsed.path == "/api/config":
            query = parse_qs(parsed.query)
            classe = query.get("classe", [bulletins.CLASSE])[0]
            try:
                json_response(self, {"matieres": bulletins.matieres_pour_classe(classe)})
            except bulletins.ValidationErreur as exc:
                json_response(self, {"error": str(exc)}, 400)
            return
        if parsed.path == "/api/classes":
            json_response(self, {"classes": school_db.classes()})
            return
        if parsed.path == "/api/students":
            classe = parse_qs(parsed.query).get("classe", [""])[0]
            json_response(self, {"students": school_db.students(classe)})
            return
        if parsed.path == "/api/notes":
            query = parse_qs(parsed.query)
            classe = query.get("classe", [""])[0]
            trimestre = query.get("trimestre", [""])[0]
            try:
                json_response(self, {"students": school_db.notes_for_class(classe, trimestre)})
            except bulletins.ValidationErreur as exc:
                json_response(self, {"error": str(exc)}, 400)
            return
        if parsed.path == "/download":
            try:
                path = safe_path(
                    parse_qs(parsed.query).get("path", [""])[0],
                    allowed_roots=(OUTPUTS,),
                    suffixes={".pdf", ".docx"},
                )
                if not path.exists():
                    raise FileNotFoundError(path)
                data = path.read_bytes()
                self.send_response(200)
                self.send_header("Content-Type", mimetypes.guess_type(path.name)[0] or "application/octet-stream")
                safe_name = re.sub(r'[\r\n"\\]', "_", path.name)
                self.send_header("Content-Disposition", f'inline; filename="{safe_name}"; filename*=UTF-8\'\'{quote(path.name)}')
                self.send_header("Content-Length", str(len(data)))
                self.end_headers()
                self.wfile.write(data)
            except Exception as exc:
                json_response(self, {"error": str(exc)}, 404)
            return
        json_response(self, {"error": "Route introuvable."}, 404)

    def do_POST(self):
        if self._reject_untrusted_request():
            return
        if self.path == "/api/upload":
            self.upload()
            return
        if self.path == "/api/generate":
            self.generate()
            return
        if self.path == "/api/db/import":
            self.import_db()
            return
        if self.path == "/api/db/export":
            self.export_db()
            return
        if self.path == "/api/students":
            self.save_student()
            return
        if self.path == "/api/notes":
            self.save_notes()
            return
        json_response(self, {"error": "Route introuvable."}, 404)

    def do_DELETE(self):
        if self._reject_untrusted_request():
            return
        parsed = urlparse(self.path)
        if parsed.path != "/api/students":
            json_response(self, {"error": "Route introuvable."}, 404)
            return
        try:
            raw_id = parse_qs(parsed.query).get("id", [""])[0]
            student_id = int(raw_id)
            if student_id <= 0:
                raise ValueError
            json_response(self, school_db.delete_student(student_id))
        except (ValueError, bulletins.ValidationErreur) as exc:
            json_response(self, {"error": str(exc) or "Identifiant d'élève invalide."}, 400)
        except Exception as exc:
            json_response(self, {"error": str(exc)}, 400)

    def upload(self):
        target = None
        try:
            content_type = self.headers.get("Content-Type", "")
            if self.headers.get_content_type() != "multipart/form-data":
                raise bulletins.ValidationErreur("L'envoi doit être un formulaire multipart.")
            raw = self.read_body(MAX_UPLOAD_BYTES)
            message = BytesParser(policy=email_policy).parsebytes(
                f"Content-Type: {content_type}\r\nMIME-Version: 1.0\r\n\r\n".encode("ascii") + raw
            )
            if not message.is_multipart():
                raise bulletins.ValidationErreur("Formulaire multipart invalide.")

            item = next((
                part for part in message.iter_parts()
                if part.get_content_disposition() == "form-data"
                and part.get_param("name", header="content-disposition") == "file"
                and part.get_filename()
            ), None)
            if item is None:
                raise bulletins.ValidationErreur("Aucun fichier Excel n'a été transmis.")

            original_name = str(item.get_filename()).replace("\\", "/").split("/")[-1]
            suffix = Path(original_name).suffix.lower()
            if suffix not in EXCEL_SUFFIXES:
                raise bulletins.ValidationErreur("Seuls les fichiers .xlsx et .xls sont acceptés.")
            file_bytes = item.get_payload(decode=True) or b""
            if not file_bytes:
                raise bulletins.ValidationErreur("Le fichier transmis est vide.")
            if len(file_bytes) > MAX_UPLOAD_BYTES:
                raise bulletins.ValidationErreur("Le fichier dépasse la taille maximale autorisée (25 Mo).")

            if suffix == ".xlsx":
                try:
                    with zipfile.ZipFile(BytesIO(file_bytes)) as workbook:
                        members = workbook.infolist()
                        if "xl/workbook.xml" not in {member.filename for member in members}:
                            raise bulletins.ValidationErreur("Le fichier .xlsx n'est pas un classeur valide.")
                        if len(members) > 2000 or sum(member.file_size for member in members) > 100 * 1024 * 1024:
                            raise bulletins.ValidationErreur("Le contenu décompressé du classeur est trop volumineux.")
                except zipfile.BadZipFile as exc:
                    raise bulletins.ValidationErreur("Le fichier .xlsx n'est pas un classeur valide.") from exc
            elif not file_bytes.startswith(bytes.fromhex("D0CF11E0A1B11AE1")):
                raise bulletins.ValidationErreur("Le fichier .xls n'est pas un classeur Excel valide.")

            stem = re.sub(r"[^\w.-]+", "_", Path(original_name).stem, flags=re.UNICODE).strip("._")[:80] or "classeur"
            filename = f"{stem}_{uuid.uuid4().hex[:8]}{suffix}"
            UPLOADS.mkdir(parents=True, exist_ok=True)
            target = UPLOADS / filename
            target.write_bytes(file_bytes)
            sheets = bulletins.lister_feuilles(target)
            json_response(self, {"name": filename, "path": str(target.resolve()), "sheets": sheets})
        except Exception as exc:
            if target is not None:
                target.unlink(missing_ok=True)
            json_response(self, {"error": str(exc)}, 400)

    def default_file(self):
        try:
            candidates = sorted(
                list(ROOT.glob("*.xlsx")) + list(ROOT.glob("*.xls")),
                key=lambda path: path.stat().st_mtime,
                reverse=True,
            )
            candidates.extend([ROOT / "Notes.xlsx", ROOT / "Notes1.xlsx"])
            target = next((path for path in candidates if path.exists()), None)
            if target is None:
                json_response(self, {"path": "", "sheets": [], "name": ""})
                return
            sheets = bulletins.lister_feuilles(target)
            json_response(self, {"name": target.name, "path": str(target), "sheets": sheets})
        except Exception as exc:
            json_response(self, {"error": str(exc)}, 400)

    def read_body(self, max_bytes):
        try:
            length = int(self.headers.get("Content-Length", "0"))
        except (TypeError, ValueError) as exc:
            raise bulletins.ValidationErreur("Taille de requête invalide.") from exc
        if length < 0:
            raise bulletins.ValidationErreur("Taille de requête invalide.")
        if length > max_bytes:
            raise bulletins.ValidationErreur("La requête dépasse la taille maximale autorisée.")
        body = self.rfile.read(length)
        if len(body) != length:
            raise bulletins.ValidationErreur("Requête incomplète.")
        return body

    def read_json(self):
        if self.headers.get_content_type() != "application/json":
            raise bulletins.ValidationErreur("Le contenu doit être au format JSON.")
        body = self.read_body(MAX_JSON_BYTES)
        if not body:
            return {}
        try:
            data = json.loads(body.decode("utf-8"))
        except (UnicodeDecodeError, json.JSONDecodeError) as exc:
            raise bulletins.ValidationErreur("JSON invalide.") from exc
        if not isinstance(data, dict):
            raise bulletins.ValidationErreur("Le JSON doit être un objet.")
        return data

    def import_db(self):
        try:
            data = self.read_json()
            file_path = safe_path(data["file"], suffixes=EXCEL_SUFFIXES)
            classe = data.get("classe", bulletins.CLASSE)
            selections = data.get("selections", {})
            result = school_db.import_excel(file_path, selections, classe)
            json_response(self, result)
        except Exception as exc:
            traceback.print_exc()
            json_response(self, {"error": str(exc)}, 400)

    def export_db(self):
        try:
            data = self.read_json()
            output = school_db.export_excel(data.get("classe", "Classe"))
            sheets = bulletins.lister_feuilles(output)
            json_response(self, {"name": output.name, "path": str(output.resolve()), "sheets": sheets})
        except Exception as exc:
            traceback.print_exc()
            json_response(self, {"error": str(exc)}, 400)

    def save_student(self):
        try:
            student = school_db.save_student(self.read_json())
            json_response(self, {"student": student})
        except Exception as exc:
            traceback.print_exc()
            json_response(self, {"error": str(exc)}, 400)

    def save_notes(self):
        try:
            data = self.read_json()
            result = school_db.save_notes(data.get("classe", ""), data.get("trimestre", ""), data.get("rows", []))
            json_response(self, result)
        except Exception as exc:
            traceback.print_exc()
            json_response(self, {"error": str(exc)}, 400)

    def generate(self):
        try:
            data = self.read_json()
            file_path = safe_path(data["file"], suffixes=EXCEL_SUFFIXES)
            output = OUTPUTS
            annee = data.get("annee", bulletins.ANNEE)
            ceb = data.get("ceb", bulletins.CEB)
            ecole = data.get("ecole", bulletins.ECOLE)
            classe = data.get("classe", bulletins.CLASSE)
            selections = data.get("selections", {})
            if not isinstance(selections, dict):
                raise bulletins.ValidationErreur("Sélection des feuilles invalide.")
            available_sheets = set(bulletins.lister_feuilles(file_path))

            def selected_sheet(code):
                sheet = selections.get(code)
                if not isinstance(sheet, str) or not sheet.strip():
                    raise bulletins.ValidationErreur(f"Aucune feuille sélectionnée pour {code}.")
                if sheet not in available_sheets:
                    raise bulletins.ValidationErreur(f"La feuille {sheet!r} n'existe pas dans le classeur.")
                return sheet

            docs = []
            warnings = []

            def add(label, result):
                warnings.extend(result.get("avertissements", []))
                path = Path(result.get("pdf_path") or result.get("docx_path")).resolve()
                docs.append({
                    "label": label,
                    "students": result["eleves"],
                    "pages": result["pages"],
                    "url": "/download?path=" + quote(str(path)),
                })

            kind = data.get("kind")
            term = str(data.get("term") or "").strip()
            if kind == "trimester":
                label = {"1er Trimestre": "PREMIER TRIMESTRE", "2eme Trimestre": "DEUXIEME TRIMESTRE", "3eme Trimestre": "TROISIEME TRIMESTRE"}[term]
                add("Bulletins " + label, bulletins.generer_bulletins_trimestre(file_path, selected_sheet(term), label, output, annee, ceb, ecole, classe))
            elif kind == "all_trimesters":
                for code, label in [("1er Trimestre", "PREMIER TRIMESTRE"), ("2eme Trimestre", "DEUXIEME TRIMESTRE"), ("3eme Trimestre", "TROISIEME TRIMESTRE")]:
                    add("Bulletins " + label, bulletins.generer_bulletins_trimestre(file_path, selected_sheet(code), label, output, annee, ceb, ecole, classe))
            elif kind == "annual":
                selected = [
                    (code, selected_sheet(label))
                    for code, label in [("T1", "1er Trimestre"), ("T2", "2eme Trimestre"), ("T3", "3eme Trimestre")]
                ]
                add("Bulletins annuels", bulletins.generer_bulletins_annuels(file_path, selected, output, annee, ceb, ecole, classe))
            elif kind == "proposal":
                selected = [
                    (code, selected_sheet(label))
                    for code, label in [("T1", "1er Trimestre"), ("T2", "2eme Trimestre"), ("T3", "3eme Trimestre")]
                ]
                add("Proposition de fin d'année", bulletins.generer_proposition_fin_annee(file_path, selected, output, annee=annee.replace("ANNEE SCOLAIRE ", ""), ceb=ceb.replace("CEB DE ", ""), ecole=ecole.replace("ECOLE DE ", ""), classe=classe))
            elif kind == "synoptic":
                label = {"1er Trimestre": "PREMIER TRIMESTRE", "2eme Trimestre": "DEUXIEME TRIMESTRE", "3eme Trimestre": "TROISIEME TRIMESTRE"}[term]
                add("Tableau synoptique " + label, bulletins.generer_tableau_synoptique(file_path, selected_sheet(term), label, output, annee, ceb, ecole, classe))
            else:
                raise bulletins.ValidationErreur("Action inconnue.")

            json_response(self, {"message": "Génération terminée.", "documents": docs, "warnings": warnings})
        except Exception as exc:
            traceback.print_exc()
            json_response(self, {"error": str(exc)}, 400)


def run(host="127.0.0.1", port=8013, open_browser=True):
    if host.lower() != "localhost":
        try:
            if not ipaddress.ip_address(host).is_loopback:
                raise ValueError("Le serveur doit rester lié à une adresse locale (127.0.0.1 ou localhost).")
        except ValueError as exc:
            if str(exc).startswith("Le serveur doit rester"):
                raise
            raise ValueError("Adresse d'écoute invalide ; utilisez 127.0.0.1 ou localhost.") from exc
    server = ThreadingHTTPServer((host, port), Handler)
    url_host = "localhost" if host == "localhost" else "127.0.0.1"
    url = f"http://{url_host}:{server.server_port}"
    print(f"Interface disponible sur {url}")
    if open_browser:
        threading.Timer(0.6, lambda: webbrowser.open(url)).start()
    server.serve_forever()


if __name__ == "__main__":
    run()
