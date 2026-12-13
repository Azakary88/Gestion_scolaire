# Gestion scolaire

Application locale de saisie des élèves et des notes, d'import/export Excel et de génération de bulletins PDF/DOCX.

## Installation

Python **3.11 64 bits** est la version testée et recommandée. Avec Python 3.15 et la version de pandas fixée dans `requirements.txt`, `pip` peut ne pas trouver de paquet binaire compatible et tenter une compilation native, bloquée dans certains environnements Windows. Utilisez Python 3.11 pour cette version de l'application.

Windows PowerShell :

```powershell
py -3.11 -m venv .venv
.\.venv\Scripts\python.exe -m pip install --upgrade pip
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
```

Linux/macOS :

```bash
python3.11 -m venv .venv
source .venv/bin/activate
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
```

Sous Windows, `lancer_app.bat` utilise `.venv` s'il existe. L'interface web s'ouvre sur `http://127.0.0.1:8013`. Vous pouvez aussi lancer directement :

```powershell
.\.venv\Scripts\python.exe web_app.py
```

Si l'installation sous Windows essaie de compiler `pandas` et échoue, vérifiez `py -0p`, supprimez l'environnement `.venv` créé avec la mauvaise version, puis recréez-le avec `py -3.11 -m venv .venv`.

Si Python affiche ensuite `DLL load failed` en important `lxml`, Windows bloque une extension native utilisée pour les documents Word. Les fonctions PDF et base de données restent disponibles; la génération Word affichera une erreur explicite. Vérifiez l'import avec :

```powershell
.\.venv\Scripts\python.exe -c "import lxml.etree; print('lxml OK')"
```

Si Windows bloque encore le fichier `.pyd`, demandez à l'administrateur système de vérifier la stratégie de contrôle d'application plutôt que de la désactiver.

L'interface Tkinter historique reste disponible avec `python interface_bulletins.py`.

## Utilisation et données

- Importez un fichier `.xlsx` ou `.xls`, puis choisissez les feuilles des trimestres.
- Les matières sont sélectionnées selon le nom de classe : CP2 conserve ses 11 matières, CE1 utilise ses 17 matières et les notes restent limitées à 0–10. Indiquez « CP2 » ou « CE1 » dans le champ Classe et dans les classes d'élèves pour charger le bon profil.
- Pour les feuilles CE1, la colonne `Observation` n'est pas requise. Les en-têtes `Expression écrie` et `Problème` sont reconnus (l'ancienne variante `Prblème` l'est aussi); `ECP`, `Opération` et `Problème` restent des matières distinctes.
- Les bulletins PDF trimestriels et annuels utilisent une palette variée bordeaux, vert et or, sur des fonds gris clair; les tableaux synoptiques conservent leur style actuel. Ces documents sont écrits dans `bulletins/`, et la génération vérifie que le profil du classeur correspond à la classe indiquée.
- La base locale est `data/ecole_local.db`; les exports sont placés dans `exports/` et les imports dans `uploads/`.
- Le générateur de proposition produit un document Word générique si aucun modèle n'est configuré. Pour utiliser un modèle administratif, définissez `GESTION_SCOLAIRE_MODELE_PROPOSITION` vers un fichier `.docx` compatible.
- Les décisions de passage utilisent actuellement le seuil de moyenne 5/10. Vérifiez cette règle avec les consignes officielles de l'établissement avant d'émettre les décisions.

Le serveur est volontairement limité à la machine locale. Ne le publiez pas sur un réseau : il n'a pas de comptes utilisateurs ni de gestion multi-école.

## Tests

```bash
python -m unittest discover -s tests -v
```

## Confidentialité du dépôt

Les fichiers Excel, bases SQLite, pièces générées, captures et fichiers temporaires sont ignorés par Git. Les fichiers de données qui étaient déjà suivis dans les versions antérieures doivent aussi être supprimés de l'index lors du prochain commit. Leur suppression de la version courante ne purge pas les anciens commits : si le dépôt a été partagé, traitez également l'historique Git et les accès au dépôt.
