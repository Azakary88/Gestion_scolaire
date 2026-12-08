# Gestion scolaire

Application locale de saisie des élèves et des notes, d'import/export Excel et de génération de bulletins PDF/DOCX.

## Installation

Python 3.10 ou plus récent est requis.

```bash
python -m venv .venv
# Linux/macOS
source .venv/bin/activate
# Windows PowerShell : .venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
```

Sous Windows, `lancer_app.bat` démarre l'interface web. Elle s'ouvre sur `http://127.0.0.1:8013`. Sinon :

```bash
python web_app.py
```

L'interface Tkinter historique reste disponible avec `python interface_bulletins.py`.

## Utilisation et données

- Importez un fichier `.xlsx` ou `.xls`, puis choisissez les feuilles des trimestres.
- Les bulletins trimestriels, annuels, synoptiques et propositions sont écrits dans `bulletins/`.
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
