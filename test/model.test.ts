/**
 * Model tests on workbooks recalculated by LibreOffice (see scripts/make_fixtures.py):
 * every formula is recomputed and compared with the saved value, then inputs,
 * outputs and calculations are checked on two realistic models.
 */
import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { InputError, Model } from "../src/model/model.js";

/** Load a fixture workbook as a model. */
const load = (name: string, config?: ConstructorParameters<typeof Object>[0]) =>
  Model.fromXlsx(readFileSync(new URL(`./fixtures/${name}.xlsx`, import.meta.url)), { title: name, config });

describe("fidelity against LibreOffice", () => {
  for (const name of ["functions", "loan", "quote"]) {
    it(`reproduces every saved value in ${name}.xlsx`, () => {
      const report = load(name).verify();
      expect(report.mismatches).toEqual([]);
      expect(report.checked).toBeGreaterThan(5);
    });
  }

  it("reports no unsupported function or syntax error", () => {
    for (const name of ["functions", "loan", "quote"]) {
      const scan = load(name).scan();
      expect(scan.unsupported).toEqual([]);
      expect(scan.syntaxErrors).toEqual([]);
    }
  });
});

describe("loan simulator", () => {
  const model = load("loan");

  it("detects inputs from labels, defined names and validations", () => {
    const ids = model.inputs.map((i) => i.id);
    expect(ids).toEqual(["montant", "taux", "duree", "taux_assurance", "date_de_debut", "frais_de_dossier"]);
    const duree = model.inputs.find((i) => i.id === "duree");
    expect(duree).toMatchObject({ label: "Durée", kind: "number", unit: "mois", min: 12, max: 360, step: 1, default: 240 });
    expect(model.inputs.find((i) => i.id === "taux")).toMatchObject({ kind: "percent", default: 0.042 });
    expect(model.inputs.find((i) => i.id === "date_de_debut")?.kind).toBe("date");
  });

  it("detects labelled formulas as outputs", () => {
    const ids = model.outputs.map((o) => o.id);
    expect(ids).toContain("mensualite_totale");
    expect(ids).toContain("taeg");
    expect(ids).toContain("total_des_interets_echeancier");
  });

  it("computes with defaults and formats in French", () => {
    const r = model.calculate();
    expect(r.outputs.mensualite_totale?.value).toBeCloseTo(969.86, 2);
    expect(r.outputs.mensualite_totale?.text).toBe("969,86 €");
    expect(r.outputs.date_de_derniere_echeance?.text).toBe("01/12/2046");
    expect(r.outputs.taeg?.text).toBe("4,85%");
  });

  it("recomputes the whole schedule for new inputs", () => {
    const r = model.calculate({ montant: 200000, duree: 300, taux: "3,5%" });
    expect(r.inputs.taux).toBeCloseTo(0.035);
    // Closed form: 200000 * r / (1 - (1+r)^-300), r = 0.035/12
    const rate = 0.035 / 12;
    const pmt = Math.round(((200000 * rate) / (1 - (1 + rate) ** -300)) * 100) / 100;
    expect(r.outputs.mensualite_hors_assurance?.value).toBeCloseTo(pmt, 2);
    const total = r.outputs.total_des_interets_echeancier?.value as number;
    expect(Math.abs(total - (pmt * 300 - 200000))).toBeLessThan(5);
  });

  it("rejects invalid values with one message per input", () => {
    try {
      model.calculate({ duree: 400, montant: "abc", nope: 1 });
      expect.unreachable();
    } catch (e) {
      expect(e).toBeInstanceOf(InputError);
      expect((e as InputError).issues.map((i) => i.id).sort()).toEqual(["duree", "montant", "nope"]);
    }
  });

  it("returns a range as a table", () => {
    const m = load("loan", { outputs: ["mensualite_totale", { cell: "Echeancier!A2:F4", id: "first_rows" }] });
    const r = m.calculate({ montant: 100000 });
    expect(r.outputs.first_rows?.rows?.length).toBe(3);
    expect(r.outputs.first_rows?.rows?.[0]?.[2]).toBe(100000);
    expect(r.outputs.first_rows?.texts?.[0]?.[1]).toBe("01/01/2027");
  });

  it("prunes to the cells the outputs need and stays correct", () => {
    const full = JSON.stringify(model.toJSON()).length;
    const pruned = model.toJSON({ prune: true });
    expect(JSON.stringify(pruned).length).toBeLessThan(full);
    const again = Model.fromJSON(JSON.parse(JSON.stringify(pruned)));
    const values = { montant: 180000, duree: 180 };
    expect(again.calculate(values).outputs).toEqual(model.calculate(values).outputs);
  });
});

describe("price quote", () => {
  const model = load("quote");

  it("turns validation lists into choices", () => {
    expect(model.inputs.find((i) => i.id === "reference")).toMatchObject({ kind: "choice", options: ["PV-400", "ON-3K", "BAT-5", "SUP-T", "CAB-6"] });
    expect(model.inputs.find((i) => i.id === "type_de_client")?.options).toEqual(["Particulier", "Professionnel", "Revendeur"]);
    expect(model.inputs.find((i) => i.id === "livraison_express")?.kind).toBe("boolean");
    expect(model.inputs.find((i) => i.id === "code_postal")?.kind).toBe("text");
  });

  it("computes a quote", () => {
    const r = model.calculate({ reference: "bat-5", quantite: 2, type_de_client: "Particulier", livraison_express: "oui", code_postal: "301" });
    expect(r.outputs.designation?.value).toBe("Batterie 5 kWh");
    expect(r.outputs.total_ht?.value).toBe(3780);
    expect(r.outputs.frais_de_port?.value).toBe(0);
    expect(r.outputs.total_ttc?.text).toBe("4\u202f536,00 €");
    expect(r.outputs.delai_estime?.text).toBe("15 jours");
    expect(r.outputs.libelle?.value).toBe("2 x Batterie 5 kWh — 4,536.00 € TTC");
  });

  it("rejects values outside a choice list", () => {
    expect(() => model.calculate({ type_de_client: "VIP" })).toThrow(/expected one of/);
  });

  it("accepts a configuration", () => {
    const m = load("quote", {
      title: "Devis solaire",
      inputs: ["Devis!B3", { cell: "B4", label: "Nombre" }],
      outputs: ["total_ttc"],
    });
    expect(m.title).toBe("Devis solaire");
    expect(m.inputs.map((i) => [i.id, i.label])).toEqual([
      ["reference", "Référence"],
      ["nombre", "Nombre"],
    ]);
  });
});
