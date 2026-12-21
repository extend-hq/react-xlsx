import { createHash } from "node:crypto";
import { copyFileSync, mkdirSync, readFileSync } from "node:fs";
import { createRequire } from "node:module";
import { dirname, join } from "node:path";

const require = createRequire(new URL("../packages/react-xlsx/package.json", import.meta.url));
const wasmSource = new URL("../packages/react-xlsx/src/duke-sheets/generated/duke_sheets_wasm_bg.wasm", import.meta.url);
const distDir = new URL("../packages/react-xlsx/dist/", import.meta.url);

mkdirSync(distDir, { recursive: true });
copyFileSync(new URL("../packages/react-xlsx/src/office-art/generated/THIRD-PARTY-NOTICES.txt", import.meta.url), new URL("office-art-THIRD-PARTY-NOTICES.txt", distDir));
copyFileSync(new URL("../packages/react-xlsx/src/office-art/generated/provenance.json", import.meta.url), new URL("office-art-provenance.json", distDir));
copyFileSync(new URL("../packages/react-xlsx/src/duke-sheets/generated/LICENSE", import.meta.url), new URL("duke-sheets-LICENSE.txt", distDir));
copyFileSync(new URL("../packages/react-xlsx/src/duke-sheets/generated/provenance.json", import.meta.url), new URL("duke-sheets-provenance.json", distDir));
copyFileSync(wasmSource, new URL("duke_sheets_wasm_bg.wasm", distDir));

const runtime = dirname(require.resolve("@extend-ai/xlsx-office-runtime/office_charts_bg.wasm"));
copyFileSync(join(runtime, "Office-Font-Licenses.txt"), new URL("Office-Font-Licenses.txt", distDir));

for (const name of ["preact"]) {
  const directory = dirname(require.resolve(`${name}/package.json`));
  copyFileSync(join(directory, "LICENSE"), new URL(`${name}-LICENSE.txt`, distDir));
}

const localCharts = "@extend-ai/duke-office-charts" in require("./package.json").devDependencies;
const chartsDirectory = localCharts ? dirname(require.resolve("@extend-ai/duke-office-charts/package.json")) : runtime;
for (const name of ["LICENSE", "MAP-DATA-LICENSE", "FONT-DATA-LICENSE", "THIRD-PARTY-NOTICES.txt"]) {
  const bundled = `duke-office-charts-${name}${name.endsWith(".txt") ? "" : ".txt"}`;
  copyFileSync(join(chartsDirectory, localCharts ? name : bundled), new URL(bundled, distDir));
}

const provenance = JSON.parse(readFileSync(new URL("../vendor/duke-office-charts-0.3.12.json", import.meta.url), "utf8"));
for (const [name, digest, path] of [
  ["office_charts_bg.wasm", provenance.coreWasmSha256, "office_charts_bg.wasm"],
  ["office_charts_full_bg.wasm", provenance.fullWasmSha256, "full/office_charts_bg.wasm"]
]) {
  const source = localCharts ? require.resolve(`@extend-ai/duke-office-charts/${path}`) : join(runtime, name);
  if (!localCharts && createHash("sha256").update(readFileSync(source)).digest("hex") !== digest) {
    throw new Error(`Unexpected chart runtime digest for ${name}`);
  }
  copyFileSync(source, new URL(name, distDir));
}
