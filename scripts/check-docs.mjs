// Lists top-level declarations that are not preceded by a TSDoc comment.
import { readFileSync, readdirSync, statSync } from "node:fs";
import { join } from "node:path";

/** Recursively collect .ts files under a directory. */
function walk(dir) {
  return readdirSync(dir).flatMap((f) => {
    const p = join(dir, f);
    return statSync(p).isDirectory() ? walk(p) : p.endsWith(".ts") ? [p] : [];
  });
}

const decl = /^(export\s+)?(default\s+)?(async\s+)?(function|class|interface|type|const|let|enum)\s+\w+/;
let missing = 0;
for (const file of walk(process.argv[2] ?? "src")) {
  const lines = readFileSync(file, "utf8").split("\n");
  lines.forEach((line, i) => {
    if (!decl.test(line)) return;
    let j = i - 1;
    while (j >= 0 && lines[j].trim() === "") j--;
    if (j >= 0 && lines[j].trim().endsWith("*/")) return;
    missing++;
    console.log(`${file}:${i + 1}: ${line.trim().slice(0, 80)}`);
  });
}
process.exit(missing ? 1 : 0);
