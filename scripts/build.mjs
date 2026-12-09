// Usage: BASE_URL=https://example.github.io/serienpost CLIENT_ID=<Entra-App-ID> node scripts/build.mjs
import { build } from "esbuild";
import { readFileSync, writeFileSync, mkdirSync, cpSync, existsSync } from "node:fs";

const BASE_URL = (process.env.BASE_URL || "https://localhost:3000").replace(/\/$/, "");
const ADDIN_ID = "6b1f2c3e-5d84-4a1b-9f0e-7c2a8d4e1b55";

mkdirSync("dist", { recursive: true });
await build({
  entryPoints: ["src/main.js"],
  bundle: true,
  minify: true,
  format: "iife",
  target: "es2019",
  outfile: "dist/taskpane.js",
  logLevel: "warning",
  define: { __DEFAULT_CLIENT_ID__: JSON.stringify(process.env.CLIENT_ID || "") },
});
for (const f of ["taskpane.html", "taskpane.css", "hilfe.html"]) {
  if (existsSync("src/" + f)) cpSync("src/" + f, "dist/" + f);
}
cpSync("assets", "dist/assets", { recursive: true });
const manifest = readFileSync("manifest.template.xml", "utf8")
  .replaceAll("${BASE_URL}", BASE_URL)
  .replaceAll("${ADDIN_ID}", ADDIN_ID);
writeFileSync("dist/manifest.xml", manifest);
console.log("Build fertig für", BASE_URL);
