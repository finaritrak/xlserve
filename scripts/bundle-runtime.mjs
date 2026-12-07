// Bundles the browser runtime (src/runtime.ts) into dist/runtime.js, an IIFE
// exposing the global `Xlserve`, embedded by `xlserve build` and `xlserve serve`.
import { build } from "esbuild";

await build({
  entryPoints: ["src/runtime.ts"],
  outfile: "dist/runtime.js",
  bundle: true,
  format: "iife",
  globalName: "Xlserve",
  platform: "browser",
  target: "es2020",
  minify: true,
  legalComments: "none",
  logLevel: "warning",
});
