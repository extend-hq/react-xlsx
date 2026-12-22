// Embeds the artwork renderer from the installed @extend-ai/office-art package.
// With --check, verifies that the committed copy came from that package.
import { createHash } from "node:crypto";
import { readFileSync, writeFileSync } from "node:fs";
import { createRequire } from "node:module";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";
import { gunzipSync, gzipSync } from "node:zlib";

const output = fileURLToPath(new URL("../packages/react-xlsx/src/office-art/generated/", import.meta.url));
const require = createRequire(new URL("../packages/react-xlsx/package.json", import.meta.url));
const manifestPath = require.resolve("@extend-ai/office-art/package.json");
const source = dirname(manifestPath);
const { name, version } = JSON.parse(readFileSync(manifestPath, "utf8"));
const read = (file) => readFileSync(join(source, file), "utf8");
const wasm = readFileSync(join(source, "generated/extend_ai_office_art_bg.wasm"));

const files = {
  "office_art.js": read("generated/extend_ai_office_art.js").replaceAll("extend_ai_office_art_bg.wasm", "office_art_bg.wasm").replace("extend_ai_office_art.d.ts", "office_art.d.ts"),
  "office_art.d.ts": read("generated/extend_ai_office_art.d.ts"),
  "payload.d.ts": "declare const payload: string;\nexport default payload;\n",
  "THIRD-PARTY-NOTICES.txt": `${read("THIRD-PARTY-NOTICES.txt").trimEnd()}\n\n--------------------\n\n${read("FONT-DATA-LICENSE").trimEnd()}\n`,
  "provenance.json": `${JSON.stringify({ package: name, version, wasmSha256: createHash("sha256").update(wasm).digest("hex") }, null, 2)}\n`
};

if (process.argv.includes("--check")) {
  const { default: payload } = await import(new URL("../packages/react-xlsx/src/office-art/generated/payload.js", import.meta.url));
  const current = Object.entries(files).every(([file, text]) => readFileSync(join(output, file), "utf8") === text)
    && gunzipSync(Buffer.from(payload, "base64")).equals(wasm);
  if (!current) throw new Error(`Office artwork bindings do not match ${name} ${version}. Run pnpm build:office-art.`);
} else {
  for (const [file, text] of Object.entries(files)) writeFileSync(join(output, file), text);
  writeFileSync(join(output, "payload.js"), `export default "${gzipSync(wasm, { level: 9 }).toString("base64")}";\n`);
}
