// Parses the example workbooks into web/src/samples.json, so the studio can
// offer them without shipping .xlsx files. Run after `npm run build`.
import { readFileSync, writeFileSync } from "node:fs";
import { readXlsx } from "../dist/index.js";

const samples = [
  { id: "pret", name: "Simulateur de prêt", file: "pret-immobilier.xlsx" },
  { id: "devis", name: "Devis", file: "devis.xlsx" },
].map((s) => ({
  ...s,
  workbook: readXlsx(readFileSync(new URL(`../examples/${s.file}`, import.meta.url))),
  config: JSON.parse(readFileSync(new URL(`../examples/${s.file.replace(".xlsx", ".xlserve.json")}`, import.meta.url), "utf8")),
}));
writeFileSync(new URL("../web/src/samples.json", import.meta.url), JSON.stringify(samples));
console.log(`wrote web/src/samples.json (${samples.length} samples)`);
