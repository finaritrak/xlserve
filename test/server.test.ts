/**
 * HTTP API tests: a real server on a random port, serving the loan fixture.
 */
import { readFileSync } from "node:fs";
import type { AddressInfo } from "node:net";
import { afterAll, beforeAll, describe, expect, it } from "vitest";
import { Model } from "../src/model/model.js";
import { serve } from "../src/server.js";

const model = Model.fromXlsx(readFileSync(new URL("./fixtures/loan.xlsx", import.meta.url)), { title: "Prêt" });
const server = serve({ model: () => model, runtime: "var Xlserve={boot:function(){}};" });
let base = "";

beforeAll(async () => {
  await new Promise<void>((resolve) => server.listen(0, "127.0.0.1", resolve));
  base = `http://127.0.0.1:${(server.address() as AddressInfo).port}`;
});
afterAll(() => new Promise<void>((resolve) => server.close(() => resolve())));

/** POST JSON and return status and parsed body. */
async function post(path: string, body: unknown): Promise<{ status: number; body: any }> {
  const res = await fetch(base + path, { method: "POST", headers: { "content-type": "application/json" }, body: typeof body === "string" ? body : JSON.stringify(body) });
  return { status: res.status, body: await res.json() };
}

describe("HTTP API", () => {
  it("serves the calculator page with the model inline", async () => {
    const res = await fetch(`${base}/`);
    const html = await res.text();
    expect(res.headers.get("content-type")).toMatch(/text\/html/);
    expect(html).toContain('<script type="application/json" id="xlserve-model">');
    expect(html).toContain("Mensualité totale");
    expect(html).toContain(`"api":"${base}"`);
  });

  it("describes inputs and outputs", async () => {
    const schema = await (await fetch(`${base}/api/schema`)).json();
    expect(schema.title).toBe("Prêt");
    expect(schema.inputs.map((i: { id: string }) => i.id)).toContain("montant");
  });

  it("computes from a JSON body, bare or wrapped", async () => {
    const a = await post("/api/calculate", { montant: 100000, duree: 120 });
    const b = await post("/api/calculate", { inputs: { montant: 100000, duree: 120 } });
    expect(a.status).toBe(200);
    expect(a.body.outputs.mensualite_totale.value).toBeGreaterThan(1000);
    expect(b.body).toEqual(a.body);
  });

  it("computes from query parameters", async () => {
    const res = await fetch(`${base}/api/calculate?montant=100000&duree=120`);
    const body = await res.json();
    expect(body.inputs.montant).toBe(100000);
  });

  it("returns 400 with one issue per invalid input", async () => {
    const r = await post("/api/calculate", { duree: 5, taux: "beaucoup" });
    expect(r.status).toBe(400);
    expect(r.body.error).toBe("invalid_input");
    expect(r.body.issues).toEqual(
      expect.arrayContaining([
        expect.objectContaining({ id: "duree", code: "min", limit: 12 }),
        expect.objectContaining({ id: "taux", code: "number" }),
      ]),
    );
  });

  it("rejects malformed JSON", async () => {
    const r = await post("/api/calculate", "{oops");
    expect(r.status).toBe(400);
    expect(r.body.error).toBe("invalid_json");
  });

  it("publishes an OpenAPI document matching the inputs", async () => {
    const doc = await (await fetch(`${base}/openapi.json`)).json();
    expect(doc.openapi).toBe("3.1.0");
    const duree = doc.components.schemas.Inputs.properties.duree;
    expect(duree).toMatchObject({ type: "integer", minimum: 12, maximum: 360, default: 240 });
    expect(doc.paths["/api/calculate"].post.operationId).toBe("calculate");
  });

  it("allows cross-origin calls", async () => {
    const res = await fetch(`${base}/api/calculate`, { method: "OPTIONS" });
    expect(res.status).toBe(204);
    expect(res.headers.get("access-control-allow-origin")).toBe("*");
  });
});
