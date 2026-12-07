#!/usr/bin/env node
/**
 * Command-line interface.
 *
 * ```
 * xlserve scan  model.xlsx            # what xlserve understands of the workbook
 * xlserve init  model.xlsx            # write model.xlserve.json to customise it
 * xlserve calc  model.xlsx a=1 b=2    # compute once in the terminal
 * xlserve serve model.xlsx            # calculator page + JSON API, reloads on save
 * xlserve build model.xlsx            # standalone HTML calculator
 * ```
 * @packageDocumentation
 */
import { existsSync, readFileSync, watch, writeFileSync } from "node:fs";
import { basename, dirname, extname, join, resolve } from "node:path";
import { parseArgs } from "node:util";
import { ConfigError, InputError, Model } from "./model/model.js";
import type { Config } from "./model/types.js";
import { renderPage } from "./page.js";
import { serve } from "./server.js";
import { WorkbookError } from "./xlsx/reader.js";

/** Version printed by `--version`. */
const VERSION = "0.1.0";

/** Text printed by `--help`. */
const HELP = `xlserve ${VERSION} — turn an Excel model into a web calculator and a JSON API

Usage
  xlserve scan  <model.xlsx> [--json]            Show detected inputs, outputs and fidelity
  xlserve init  <model.xlsx>                     Write <model>.xlserve.json to customise detection
  xlserve calc  <model.xlsx> [id=value ...]      Compute once (--json for machine output)
  xlserve serve <model.xlsx> [--port 3000]       Calculator page + API, reloads when the file changes
  xlserve build <model.xlsx> [-o calculator.html] Standalone HTML calculator (works offline)

Options
  -c, --config <file>   Configuration file (default: <model>.xlserve.json when present)
  -p, --port <n>        Port for serve (default: $PORT or 3000)
      --host <addr>     Interface for serve (default: 127.0.0.1)
  -o, --out <file>      Output file for build
      --json            JSON output for scan and calc
  -h, --help            Show this help
  -v, --version         Show the version
`;

/** True when ANSI styling is allowed (a terminal, and NO_COLOR unset). */
const tty = process.stdout.isTTY && !process.env.NO_COLOR;
/** Bold text. */
const bold = (s: string) => (tty ? `\x1b[1m${s}\x1b[22m` : s);
/** Dimmed text. */
const dim = (s: string) => (tty ? `\x1b[2m${s}\x1b[22m` : s);
/** Green text. */
const green = (s: string) => (tty ? `\x1b[32m${s}\x1b[39m` : s);
/** Red text. */
const red = (s: string) => (tty ? `\x1b[31m${s}\x1b[39m` : s);

/** Error shown to the user without a stack trace. */
class UsageError extends Error {}

/** Path of the configuration file sitting next to a workbook. */
const configPathFor = (file: string) => join(dirname(file), `${basename(file, extname(file))}.xlserve.json`);

/** Load the configuration: explicit file, or the one next to the workbook. */
function loadConfig(file: string, explicit?: string): Config | undefined {
  const path = explicit ?? configPathFor(file);
  if (!existsSync(path)) {
    if (explicit) throw new UsageError(`Configuration file not found: ${explicit}`);
    return undefined;
  }
  try {
    return JSON.parse(readFileSync(path, "utf8")) as Config;
  } catch (e) {
    throw new UsageError(`Invalid JSON in ${path}: ${(e as Error).message}`);
  }
}

/** Build the model of a workbook. */
function loadModel(file: string, config?: string): Model {
  if (!existsSync(file)) throw new UsageError(`File not found: ${file}`);
  return Model.fromXlsx(readFileSync(file), { title: basename(file, extname(file)), config: loadConfig(file, config) });
}

/** Source of the browser runtime, built next to this file. */
function runtime(): string {
  const url = new URL("./runtime.js", import.meta.url);
  if (!existsSync(url)) throw new UsageError("Browser runtime missing (dist/runtime.js): run `npm run build`.");
  return readFileSync(url, "utf8");
}

/** Pad a string to a width, cutting it when too long. */
function pad(s: string, n: number): string {
  return s.length > n ? `${s.slice(0, n - 1)}…` : s.padEnd(n);
}

/** `xlserve scan`. */
function scan(file: string, config: string | undefined, asJson: boolean): void {
  const model = loadModel(file, config);
  const report = model.scan();
  const fidelity = model.verify();
  const sample = model.calculate();
  if (asJson) {
    console.log(JSON.stringify({ ...report, fidelity, sample: sample.outputs }, null, 2));
    return;
  }
  const formulas = report.sheets.reduce((s, x) => s + x.formulas, 0);
  console.log(`${bold(basename(file))} ${dim(`— ${report.sheets.length} sheet(s), ${formulas} formula(s)`)}`);
  const ok = fidelity.checked - fidelity.mismatches.length;
  const line = `${ok}/${fidelity.checked} formulas reproduce the values saved in the file`;
  console.log(fidelity.mismatches.length ? red(`✗ ${line}`) : green(`✓ ${line}`));
  for (const m of fidelity.mismatches.slice(0, 10)) {
    console.log(`  ${m.cell}  =${m.formula}  ${dim("file:")} ${String(m.expected)}  ${dim("xlserve:")} ${String(m.actual)}`);
  }
  if (fidelity.skipped) console.log(dim(`  (${fidelity.skipped} skipped: no saved value or volatile functions)`));

  console.log(`\n${bold(`Inputs (${report.inputs.length})`)}`);
  for (const i of report.inputs) {
    const extra = [i.kind, i.options ? `[${i.options.join(" | ")}]` : "", i.min !== undefined ? `≥ ${i.min}` : "", i.max !== undefined ? `≤ ${i.max}` : "", i.unit ?? ""].filter(Boolean).join(" ");
    console.log(`  ${pad(i.id, 24)} ${pad(i.label, 30)} ${dim(pad(i.cell, 18))} ${extra} ${dim(`= ${String(i.default)}`)}`);
  }
  console.log(`\n${bold(`Outputs (${report.outputs.length})`)}`);
  for (const o of report.outputs) {
    const v = sample.outputs[o.id];
    const shown = v?.rows ? `${v.rows.length} row(s)` : (v?.text ?? "");
    console.log(`  ${pad(o.id, 24)} ${pad(o.label, 30)} ${dim(pad(o.cell, 18))} ${shown}`);
  }
  if (report.unsupported.length) {
    console.log(`\n${red(bold("Unsupported functions"))}`);
    for (const u of report.unsupported) console.log(`  ${u.name.padEnd(14)} ${dim(u.cells.slice(0, 5).join(", ") + (u.cells.length > 5 ? ` (+${u.cells.length - 5})` : ""))}`);
  }
  if (report.syntaxErrors.length) {
    console.log(`\n${red(bold("Formulas that could not be read"))}`);
    for (const e of report.syntaxErrors.slice(0, 10)) console.log(`  ${e.cell}  =${e.formula}  ${dim(e.message)}`);
  }
  console.log(dim(`\nNext: xlserve serve ${basename(file)}   ·   xlserve init ${basename(file)} to adjust inputs and outputs`));
}

/** `xlserve init`. */
function init(file: string): void {
  const model = loadModel(file);
  const path = configPathFor(file);
  if (existsSync(path)) throw new UsageError(`${path} already exists.`);
  const config: Config = {
    title: model.title,
    locale: model.locale,
    inputs: model.inputs.map(({ id, label, cell, kind, unit, min, max, step, options }) => ({ cell, id, label, kind, unit, min, max, step, options })),
    outputs: model.outputs.map(({ id, label, cell }) => ({ cell, id, label })),
  };
  writeFileSync(path, `${JSON.stringify(config, null, 2)}\n`);
  console.log(`Wrote ${path}. Edit labels, ids, bounds, or add a range like "Sheet1!A1:D20" to outputs.`);
}

/** Parse `id=value` arguments. */
function assignments(args: string[]): Record<string, string> {
  const out: Record<string, string> = {};
  for (const a of args) {
    const i = a.indexOf("=");
    if (i <= 0) throw new UsageError(`Expected id=value, got "${a}"`);
    out[a.slice(0, i)] = a.slice(i + 1);
  }
  return out;
}

/** `xlserve calc`. */
function calc(file: string, config: string | undefined, args: string[], asJson: boolean): void {
  const model = loadModel(file, config);
  const result = model.calculate(assignments(args));
  if (asJson) {
    console.log(JSON.stringify(result, null, 2));
    return;
  }
  for (const o of model.outputs) {
    const v = result.outputs[o.id];
    if (!v) continue;
    if (v.texts) {
      console.log(bold(o.label));
      for (const row of v.texts) if (row.some((c) => c)) console.log(`  ${row.map((c) => c.padStart(14)).join(" ")}`);
    } else console.log(`${pad(o.label, 34)} ${bold(v.text)}`);
  }
}

/** `xlserve build`. */
function build(file: string, config: string | undefined, out: string | undefined): void {
  const model = loadModel(file, config);
  const target = out ?? join(dirname(file), `${basename(file, extname(file))}.html`);
  const html = renderPage(model.toJSON({ prune: true }), runtime(), { subtitle: basename(file) });
  writeFileSync(target, html);
  console.log(`Wrote ${target} (${(html.length / 1024).toFixed(0)} KB, works offline).`);
}

/** `xlserve serve`. */
function serveCommand(file: string, config: string | undefined, port: number, host: string): void {
  let model = loadModel(file, config);
  const server = serve({ model: () => model, runtime: runtime(), subtitle: basename(file) });
  server.listen(port, host, () => {
    const url = `http://${host === "0.0.0.0" ? "localhost" : host}:${port}`;
    console.log(`${bold(model.title)} ${dim(`— ${model.inputs.length} input(s), ${model.outputs.length} output(s)`)}`);
    console.log(`  Calculator  ${url}/`);
    console.log(`  API         POST ${url}/api/calculate`);
    console.log(`  OpenAPI     ${url}/openapi.json`);
    console.log(dim(`Watching ${basename(file)}: save it in Excel and the API follows.`));
  });
  let timer: ReturnType<typeof setTimeout> | undefined;
  const reload = () => {
    clearTimeout(timer);
    timer = setTimeout(() => {
      try {
        model = loadModel(file, config);
        console.log(green(`↻ reloaded ${basename(file)} at ${new Date().toLocaleTimeString()}`));
      } catch (e) {
        console.error(red(`✗ reload failed: ${(e as Error).message} (keeping the previous version)`));
      }
    }, 300);
  };
  // Watch the directory: Excel replaces the file on save rather than writing in place.
  watch(dirname(resolve(file)), (_event, name) => {
    if (name === basename(file) || name === basename(configPathFor(file))) reload();
  });
}

/** Entry point. */
function main(argv: string[]): void {
  const { values, positionals } = parseArgs({
    args: argv,
    allowPositionals: true,
    options: {
      config: { type: "string", short: "c" },
      port: { type: "string", short: "p" },
      host: { type: "string" },
      out: { type: "string", short: "o" },
      json: { type: "boolean" },
      help: { type: "boolean", short: "h" },
      version: { type: "boolean", short: "v" },
    },
  });
  if (values.version) {
    console.log(VERSION);
    return;
  }
  const [command, file, ...rest] = positionals;
  if (values.help || !command) {
    console.log(HELP);
    return;
  }
  if (!file) throw new UsageError(`Missing workbook: xlserve ${command} <model.xlsx>`);
  switch (command) {
    case "scan":
      return scan(file, values.config, !!values.json);
    case "init":
      return init(file);
    case "calc":
      return calc(file, values.config, rest, !!values.json);
    case "build":
      return build(file, values.config, values.out);
    case "serve": {
      const port = Number(values.port ?? process.env.PORT ?? 3000);
      if (!Number.isInteger(port) || port < 0 || port > 65535) throw new UsageError(`Invalid port: ${values.port}`);
      return serveCommand(file, values.config, port, values.host ?? "127.0.0.1");
    }
    default:
      throw new UsageError(`Unknown command "${command}". Run xlserve --help.`);
  }
}

try {
  main(process.argv.slice(2));
} catch (e) {
  if (e instanceof InputError) {
    console.error(red("Invalid inputs:"));
    for (const i of e.issues) console.error(`  ${i.id}: ${i.message}`);
  } else if (e instanceof UsageError || e instanceof ConfigError || e instanceof WorkbookError || (e as { code?: string }).code === "ERR_PARSE_ARGS_UNKNOWN_OPTION") {
    console.error(red((e as Error).message));
  } else throw e;
  process.exitCode = 1;
}
