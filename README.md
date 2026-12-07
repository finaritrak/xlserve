# xlserve

**Votre modèle Excel devient une calculatrice web et une API JSON, qui calculent exactement comme le classeur.**

[![CI](https://github.com/finaritrak/xlserve/actions/workflows/ci.yml/badge.svg)](https://github.com/finaritrak/xlserve/actions/workflows/ci.yml)
[![npm](https://img.shields.io/npm/v/xlserve.svg)](https://www.npmjs.com/package/xlserve)
[![licence MIT](https://img.shields.io/badge/licence-MIT-green.svg)](LICENSE)

Dans beaucoup d'entreprises, la vraie logique métier vit dans un fichier Excel : la grille tarifaire, le simulateur de prêt, le calcul de commission, le devis. Le jour où il faut la mettre sur un site ou la brancher à une autre application, on la réécrit à la main, puis le code et le fichier divergent.

xlserve prend le fichier tel quel :

```bash
npx xlserve serve simulateur.xlsx
```

```
Simulateur de prêt immobilier — 6 input(s), 9 output(s)
  Calculator  http://127.0.0.1:3000/
  API         POST http://127.0.0.1:3000/api/calculate
  OpenAPI     http://127.0.0.1:3000/openapi.json
Watching simulateur.xlsx: save it in Excel and the API follows.
```

L'analyste continue de travailler dans Excel. À chaque enregistrement, la page et l'API se mettent à jour.

**[Essayer le studio en ligne →](https://finaritrak.github.io/xlserve/)** (le fichier reste dans votre navigateur)

![Le studio : choix des paramètres et des résultats, aperçu de la calculatrice](docs/studio.png)

## Ce que ça fait

- **Un moteur de formules Excel en TypeScript** : parseur, priorités d'opérateurs (`-2^2 = 4`), tableaux dynamiques, coercitions, codes d'erreur, bug de l'an 1900 reproduit, arrondis à 15 chiffres significatifs. **155 fonctions**, de `SUMIFS` et `XLOOKUP` à `PMT`, `XIRR` et `NETWORKDAYS`.
- **Fidélité vérifiée, pas promise** : `xlserve scan` recalcule chaque formule et la compare à la valeur enregistrée dans le fichier. Les tests font de même sur des classeurs recalculés par LibreOffice : **2 361 formules, 0 écart**.
- **Détection automatique des paramètres et des résultats** :
  - une constante lue directement par une formule et accompagnée d'un libellé devient un paramètre ;
  - une formule avec un libellé à sa gauche devient un résultat ;
  - les noms définis donnent les identifiants ;
  - les listes de validation deviennent des menus déroulants, et les validations numériques des bornes min/max ;
  - un texte court à droite de la cellule (`€`, `mois`) sert d'unité.
- **Une API typée** : validation des entrées avec un message par champ, document **OpenAPI 3.1** généré, CORS ouvert, plages renvoyées comme tableaux (un échéancier complet, par exemple).
- **Une calculatrice autonome** : `xlserve build` produit un seul fichier HTML qui fonctionne hors ligne, sans serveur, avec seulement les cellules nécessaires.
- **Recalcul à la demande** : graphe de dépendances, ordre topologique itératif (aucun débordement de pile sur 10 000 lignes chaînées) et références circulaires signalées par `#CIRC!`. Un échéancier de 360 lignes se recalcule en 4 ms environ.

## Installation

```bash
npm install -g xlserve     # ou npx xlserve …
```

Node.js 20 ou plus. Une seule dépendance d'exécution (`fflate`, pour décompresser le `.xlsx`).

## Commandes

```bash
xlserve scan  modele.xlsx              # ce que xlserve comprend du classeur, et la fidélité
xlserve init  modele.xlsx              # écrit modele.xlserve.json pour ajuster la détection
xlserve calc  modele.xlsx montant=200000 duree=300
xlserve serve modele.xlsx --port 3000  # page + API, rechargées à chaque enregistrement
xlserve build modele.xlsx -o calculatrice.html
```

Voici `xlserve scan` sur l'exemple [`examples/pret-immobilier.xlsx`](examples/pret-immobilier.xlsx) :

```
pret-immobilier.xlsx — 2 sheet(s), 2170 formula(s)
✓ 2170/2170 formulas reproduce the values saved in the file

Inputs (6)
  montant              Montant emprunté      Simulateur!B3   number € = 150000
  taux                 Taux annuel           Simulateur!B4   percent = 0.042
  duree                Durée                 Simulateur!B5   number ≥ 12 ≤ 360 mois = 240
  taux_assurance       Taux assurance        Simulateur!B6   percent = 0.0036
  date_de_debut        Date de début         Simulateur!B7   date = 46388
  frais_de_dossier     Frais de dossier      Simulateur!B8   number € = 1200

Outputs (9)
  mensualite_totale    Mensualité totale     Simulateur!B13  969,86 €
  mensualite_hors_ass… Mensualité hors assu… Simulateur!B11  924,86 €
  cout_des_interets    Coût des intérêts     Simulateur!B14  71 966,40 €
  taeg                 TAEG                  Simulateur!B17  4,85%
  …
  echeancier           Échéancier            Echeancier!A1:F361  361 row(s)
```

## L'API

```bash
curl -s localhost:3000/api/calculate \
  -H 'content-type: application/json' \
  -d '{"montant": 185000, "duree": 300, "taux": "3,85%"}'
```

```json
{
  "outputs": {
    "mensualite_totale": { "value": 1016.74, "text": "1 016,74 €" },
    "taeg": { "value": 0.04453, "text": "4,45%" },
    "echeancier": { "value": null, "text": "", "rows": [["N°", "Date", …], [1, 46388, 185000, 593.54, 367.7, 184632.3], …], "texts": [[…]] }
  },
  "inputs": { "montant": 185000, "taux": 0.0385, "duree": 300, … }
}
```

- Chaque résultat contient la valeur brute (`value`) et le texte formaté comme dans le classeur (`text`, en français par défaut).
- Les paramètres omis prennent la valeur du fichier.
- Les nombres sont acceptés avec une virgule décimale, des espaces ou un `%`, et les dates en `AAAA-MM-JJ` ou `JJ/MM/AAAA`.
- Une valeur invalide renvoie une erreur 400 qui détaille chaque champ :

```json
{ "error": "invalid_input", "issues": [{ "id": "duree", "code": "max", "message": "must be at most 360", "limit": 360 }] }
```

| Route | Rôle |
| --- | --- |
| `GET /` | la calculatrice |
| `POST /api/calculate` | paramètres en JSON (objet simple ou `{ "inputs": … }`) → résultats |
| `GET /api/calculate?montant=…` | idem, en paramètres d'URL |
| `GET /api/schema` | titre, paramètres, résultats |
| `GET /openapi.json` | description OpenAPI 3.1 (pour Postman, un générateur de client, un agent…) |

![Page servie par xlserve serve, avec l'échéancier et l'appel API prêt à copier](docs/serve.png)

## Configuration

La détection automatique convient à la plupart des classeurs tenus « proprement » : un libellé à gauche de chaque valeur. Pour le reste, `xlserve init` écrit `modele.xlserve.json` à côté du fichier, et la CLI le relit ensuite toute seule :

```json
{
  "title": "Simulateur de prêt immobilier",
  "locale": "fr",
  "inputs": [
    "montant",
    { "cell": "B5", "label": "Durée (mois)", "min": 12, "max": 360 },
    "Simulateur!B4"
  ],
  "outputs": [
    "mensualite_totale",
    { "cell": "Echeancier!A1:F361", "id": "echeancier", "label": "Échéancier" }
  ]
}
```

Une entrée peut être :
- un identifiant détecté ;
- une adresse (`B5` désigne la feuille principale) ;
- un nom défini ;
- un objet qui surcharge le libellé, l'identifiant, les bornes ou les options.

Pour les sorties, une plage est renvoyée sous forme de tableau.

## En bibliothèque

```ts
import { readFileSync } from "node:fs";
import { Model } from "xlserve";

const model = Model.fromXlsx(readFileSync("pret.xlsx"));
model.inputs;                                    // [{ id: "montant", kind: "number", default: 150000, … }]
const { outputs } = model.calculate({ montant: 200000, duree: 300, taux: 0.035 });
outputs.mensualite_totale.text;                  // "1 061,25 €"

model.verify();                                  // { checked: 2170, mismatches: [] }
const json = model.toJSON({ prune: true });      // à servir ailleurs, ou côté navigateur
```

Le moteur s'utilise aussi seul : `parseFormula`, `Evaluator`, `builtinFunctions`, `formatNumber`.

## Fonctions prises en charge

| Domaine | Fonctions |
| --- | --- |
| Maths (38) | SUM, PRODUCT, SUMSQ, SUMPRODUCT, SUMIF, SUMIFS, ABS, SIGN, INT, SQRT, EXP, LN, LOG10, LOG, POWER, PI, SIN, COS, TAN, RADIANS, DEGREES, EVEN, ODD, FACT, ROUND, ROUNDUP, ROUNDDOWN, TRUNC, MOD, QUOTIENT, MROUND, CEILING, FLOOR, CEILING.MATH, FLOOR.MATH, GCD, LCM, SEQUENCE |
| Statistiques (26) | COUNT, COUNTA, COUNTBLANK, COUNTIF, COUNTIFS, AVERAGE, AVERAGEA, AVERAGEIF, AVERAGEIFS, MAX, MIN, MAXIFS, MINIFS, MEDIAN, LARGE, SMALL, RANK, RANK.EQ, STDEV, STDEV.S, STDEV.P, STDEVP, VAR, VAR.S, VAR.P, VARP |
| Logique et information (29) | IF, IFS, SWITCH, IFERROR, IFNA, AND, OR, XOR, NOT, TRUE, FALSE, ISBLANK, ISNUMBER, ISTEXT, ISNONTEXT, ISLOGICAL, ISERROR, ISERR, ISNA, ISEVEN, ISODD, NA, N, T, ROW, COLUMN, ROWS, COLUMNS, CHOOSE |
| Recherche (8) | VLOOKUP, HLOOKUP, MATCH, INDEX, XMATCH, XLOOKUP, LOOKUP, TRANSPOSE |
| Texte (25) | CONCAT, CONCATENATE, TEXTJOIN, LEFT, RIGHT, MID, LEN, UPPER, LOWER, PROPER, TRIM, CLEAN, EXACT, REPT, SUBSTITUTE, REPLACE, FIND, SEARCH, VALUE, TEXT, FIXED, CHAR, UNICHAR, CODE, UNICODE |
| Dates (18) | DATE, TIME, YEAR, MONTH, DAY, HOUR, MINUTE, SECOND, TODAY, NOW, EDATE, EOMONTH, DAYS, WEEKDAY, DATEDIF, NETWORKDAYS, WORKDAY, YEARFRAC |
| Finance (11) | PMT, FV, PV, NPER, IPMT, PPMT, RATE, NPV, IRR, XNPV, XIRR |

Une fonction absente est signalée par `xlserve scan`, avec les cellules concernées, et donne `#NAME?` au calcul.

**Limites de la v0.1 :**
- `INDIRECT` et `OFFSET` ne sont pas pris en charge (références calculées à l'exécution) ;
- les références circulaires donnent `#CIRC!` (pas de calcul itératif) ;
- les classeurs `.xls` (ancien format) ne sont pas lus ;
- `TEXT` interprète les formats avec les conventions anglaises, comme LibreOffice en-US.

## Comment c'est testé

```bash
npm test          # 35 tests : moteur, modèle, API HTTP
npm run fixtures  # régénère les classeurs de référence (openpyxl + LibreOffice)
```

`scripts/make_fixtures.py` construit trois classeurs : 182 formules couvrant les fonctions, le simulateur de prêt et le devis. Ensuite :
1. LibreOffice les ouvre, calcule et enregistre chaque résultat.
2. Les tests recalculent toutes les formules avec xlserve et exigent une égalité stricte (tolérance relative de 1e-9).

En CI, un second job réinstalle LibreOffice et refait tout, pour que la référence ne soit jamais figée à la main.

## Architecture

```
src/
  xlsx/        lecture du .xlsx (XML minimal, formules partagées, styles, validations, noms)
  engine/      parseur → AST, évaluateur (tableaux, coercitions), 155 fonctions, formats de nombre
  model/       stockage des cellules, graphe de dépendances, détection, validation des entrées
  ui/          calculatrice sans framework (page autonome, serveur et studio)
  server.ts    API HTTP (node:http)
  cli.ts       scan · init · calc · serve · build
web/           le studio (Vite), publié sur GitHub Pages
```

Tout le code est commenté en anglais, et chaque fonction et chaque type a sa docstring TSDoc (vérifié en CI par `npm run lint:docs`).

---

## English

**xlserve turns an Excel model into a web calculator and a JSON API that compute exactly like the workbook.**

Business logic often lives in a spreadsheet: pricing grids, loan simulators, commission rules, quotes. Rewriting it by hand for a website or a backend makes the code and the file drift apart. xlserve runs the workbook itself:

- **Formula engine in TypeScript**: 155 functions, Excel operator precedence, dynamic arrays, coercion rules, error values and the 1900 leap-year bug.
- **Checked fidelity**: `xlserve scan` recomputes every formula and compares it with the value saved in the file. The test suite does the same against LibreOffice-computed workbooks: 2,361 formulas, zero mismatches.
- **Automatic detection**: labelled constants become inputs and labelled formulas become outputs. Defined names give the ids, validation lists become dropdowns and numeric validations become bounds.
- **Typed API**: per-field validation errors, an OpenAPI 3.1 document, CORS, and ranges returned as tables.
- **Standalone calculator**: one offline HTML file containing only the cells the outputs need.
- **Live reload**: `xlserve serve` watches the workbook, so saving in Excel updates the API.

```bash
npx xlserve scan  model.xlsx
npx xlserve serve model.xlsx
npx xlserve build model.xlsx -o calculator.html
```

```ts
import { Model } from "xlserve";
const model = Model.fromXlsx(bytes);
model.calculate({ amount: 200000, months: 300 }).outputs.monthly_payment.text;
```

Not supported in v0.1:
- `INDIRECT` and `OFFSET`;
- iterative calculation (circular references give `#CIRC!`);
- legacy `.xls` files.

MIT licence. All code comments are in English, with TSDoc on every function and type.

Auteur : [Aina Finaritra Rakotonindrainy](https://github.com/finaritrak)
