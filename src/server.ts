/**
 * HTTP server: the calculator page plus a JSON API.
 *
 * Routes:
 * - `GET /` — calculator page;
 * - `GET /api/schema` — title, inputs and outputs;
 * - `POST /api/calculate` — JSON inputs in, outputs out (`GET` with query parameters works too);
 * - `GET /openapi.json` — OpenAPI 3.1 description.
 * @packageDocumentation
 */
import { createServer, type IncomingMessage, type Server, type ServerResponse } from "node:http";
import { InputError, type Model } from "./model/model.js";
import { openApi } from "./openapi.js";
import { renderPage } from "./page.js";

/** Options of {@link createHandler}. */
export interface ServeOptions {
  /** Returns the current model (it may be rebuilt when the workbook changes). */
  model: () => Model;
  /** Source of the browser runtime. */
  runtime: string;
  /** Line under the title on the page. */
  subtitle?: string;
  /** Largest accepted request body, in bytes (default 1 MiB). */
  maxBody?: number;
}

/** Request handler type. */
export type Handler = (req: IncomingMessage, res: ServerResponse) => void;

/** Send a JSON response. */
function json(res: ServerResponse, status: number, body: unknown): void {
  res.writeHead(status, { "content-type": "application/json; charset=utf-8", "cache-control": "no-store" });
  res.end(JSON.stringify(body, null, status === 200 ? 0 : 2));
}

/** Read a request body, failing above `limit` bytes. */
function readBody(req: IncomingMessage, limit: number): Promise<string> {
  return new Promise((resolve, reject) => {
    const chunks: Buffer[] = [];
    let size = 0;
    req.on("data", (c: Buffer) => {
      size += c.length;
      if (size > limit) {
        reject(Object.assign(new Error("body too large"), { status: 413 }));
        req.destroy();
      } else chunks.push(c);
    });
    req.on("end", () => resolve(Buffer.concat(chunks).toString("utf8")));
    req.on("error", reject);
  });
}

/** Origin of the request, for links in the page and the OpenAPI document. */
function origin(req: IncomingMessage): string {
  const host = req.headers["x-forwarded-host"] ?? req.headers.host ?? "localhost";
  const proto = req.headers["x-forwarded-proto"] ?? "http";
  return `${String(proto)}://${String(host)}`;
}

/** Build the request handler (exported for tests and for embedding in other servers). */
export function createHandler(options: ServeOptions): Handler {
  const limit = options.maxBody ?? 1 << 20;
  return (req, res) => {
    void (async () => {
      res.setHeader("access-control-allow-origin", "*");
      res.setHeader("access-control-allow-headers", "content-type");
      res.setHeader("access-control-allow-methods", "GET, POST, OPTIONS");
      const url = new URL(req.url ?? "/", "http://local");
      const model = options.model();
      try {
        if (req.method === "OPTIONS") {
          res.writeHead(204).end();
          return;
        }
        if (url.pathname === "/" && req.method === "GET") {
          res.writeHead(200, { "content-type": "text/html; charset=utf-8", "cache-control": "no-store" });
          res.end(renderPage(model.toJSON({ prune: true }), options.runtime, { api: origin(req), ...(options.subtitle ? { subtitle: options.subtitle } : {}) }));
          return;
        }
        if (url.pathname === "/api/schema" && req.method === "GET") {
          json(res, 200, { title: model.title, inputs: model.inputs, outputs: model.outputs });
          return;
        }
        if (url.pathname === "/openapi.json" && req.method === "GET") {
          json(res, 200, openApi(model, origin(req)));
          return;
        }
        if (url.pathname === "/api/calculate" && (req.method === "POST" || req.method === "GET")) {
          let inputs: Record<string, unknown>;
          if (req.method === "GET") inputs = Object.fromEntries(url.searchParams);
          else {
            const text = await readBody(req, limit);
            let parsed: unknown;
            try {
              parsed = text.trim() ? JSON.parse(text) : {};
            } catch {
              json(res, 400, { error: "invalid_json", message: "The request body is not valid JSON." });
              return;
            }
            if (typeof parsed !== "object" || parsed === null || Array.isArray(parsed)) {
              json(res, 400, { error: "invalid_json", message: "Expected a JSON object of inputs." });
              return;
            }
            // Accept both `{ "inputs": {...} }` and the bare object.
            const obj = parsed as Record<string, unknown>;
            inputs = typeof obj.inputs === "object" && obj.inputs !== null && Object.keys(obj).length === 1 ? (obj.inputs as Record<string, unknown>) : obj;
          }
          json(res, 200, model.calculate(inputs));
          return;
        }
        json(res, url.pathname.startsWith("/api/") ? 405 : 404, { error: "not_found" });
      } catch (e) {
        if (e instanceof InputError) json(res, 400, { error: "invalid_input", issues: e.issues });
        else if ((e as { status?: number }).status === 413) json(res, 413, { error: "body_too_large" });
        else {
          console.error(e);
          json(res, 500, { error: "internal_error" });
        }
      }
    })();
  };
}

/**
 * Create the HTTP server.
 * @param options - Model provider, runtime and page options.
 */
export function serve(options: ServeOptions): Server {
  return createServer(createHandler(options));
}
