#!/usr/bin/env node
// Erzeugt manifest.xml aus manifest.template.xml.
//   node tools/build-manifest.mjs https://<github-name>.github.io/dockit
//   node tools/build-manifest.mjs https://localhost:3000 manifest.local.xml
import { readFileSync, writeFileSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { dirname, join } from "node:path";

const root = join(dirname(fileURLToPath(import.meta.url)), "..");
const base = (process.argv[2] || "").replace(/\/+$/, "");
const out = process.argv[3] || "manifest.xml";
if (!/^https:\/\//.test(base)) {
  console.error("Bitte eine https-Basis-URL angeben, z. B. https://<name>.github.io/dockit");
  process.exit(1);
}
const local = base.includes("localhost");
// feste IDs, damit ein erneutes Hochladen das Add-in ersetzt statt zu verdoppeln
const id = local ? "6b0c0f6e-3a1d-4f43-9a52-2d1a5f0e7c11" : "c4e2b7a9-5d36-4c8e-8f1b-7a2e9d4c6b20";
const xml = readFileSync(join(root, "manifest.template.xml"), "utf8")
  .replace(/^<!--.*-->\n/m, "")
  .replaceAll("{{BASE}}", base)
  .replaceAll("{{ORIGIN}}", new URL(base).origin)
  .replaceAll("{{ID}}", id)
  .replaceAll("{{SUFFIX}}", local ? " (lokal)" : "");
writeFileSync(join(root, out), xml);
console.log(`${out} geschrieben (Basis ${base})`);
