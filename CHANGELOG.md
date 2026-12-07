# Changelog

## 0.1.0 — 2026-12-07

First release.

- Excel formula engine in TypeScript: parser, array semantics, coercion and error rules, 155 functions.
- `Model`: input/output detection (labels, defined names, data validations), input validation, range outputs, pruned JSON export, `verify()` against saved values.
- CLI: `scan`, `init`, `calc`, `serve` (page + JSON API + OpenAPI 3.1, reloads on save), `build` (standalone HTML).
- Studio on GitHub Pages: drop a workbook, pick fields, preview and export.
- Reference workbooks recalculated by LibreOffice: 2,361 formulas, 0 mismatches.
