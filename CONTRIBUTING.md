# Contribuer

```bash
npm ci
npm test            # moteur, modèle, API
npm run typecheck
npm run lint:docs   # chaque déclaration doit avoir une docstring TSDoc
npm run dev         # le studio sur http://localhost:5173
```

Conventions : commentaires et docstrings en anglais, une docstring sur chaque fonction et chaque type.

## Ajouter une fonction Excel

1. L'implémenter dans le bon fichier de `src/engine/functions/` avec les aides de `helpers.ts` : `scalar()` pour une fonction élément par élément, `eager()` quand elle reçoit des plages, une `FunctionImpl` brute quand elle doit être paresseuse (comme `IF`).
2. Ajouter des cas à `test/engine.test.ts`.
3. Si LibreOffice la connaît, l'ajouter à la liste de `scripts/make_fixtures.py`, puis lancer `npm run fixtures` (il faut `openpyxl` et LibreOffice) : la valeur de référence vient alors de LibreOffice, pas de nous.

## Publier sur npm

1. Créer un jeton « Automation » sur npmjs.com et l'enregistrer comme secret `NPM_TOKEN` du dépôt.
2. Mettre à jour la version dans `package.json` et `src/cli.ts`, puis compléter `CHANGELOG.md`.
3. Publier une release GitHub `vX.Y.Z` : le workflow `publish.yml` lance `npm publish --provenance`.
