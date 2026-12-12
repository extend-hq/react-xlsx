import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import test from "node:test";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { initSync, parseXmlTree, Workbook } from "./duke-sheets/generated/duke_sheets_wasm.js";
import { configureWorkbookXmlDecoder, parseWorkbookXml } from "./workbook-xml.ts";
import { saveCellChanges } from "./cell-package.ts";
import { createXlsxMemoryStore } from "./agent/memory.ts";
import { createXlsxAgent } from "./agent/index.ts";

initSync({
  module: readFileSync(new URL("./duke-sheets/generated/duke_sheets_wasm_bg.wasm", import.meta.url)),
});
configureWorkbookXmlDecoder(parseXmlTree);
const sheetPath = "xl/worksheets/sheet1.xml";
const stylesPath = "xl/styles.xml";
function fixture(dependent = "=Sheet1!B1*2") {
  const book = new Workbook();
  const sheet = book.getSheet(0);
  sheet.setCell("A1", 12);
  sheet.setFormula("B1", "=SUM(A1:A2)");
  sheet.setCellStyleAt(0, 0, { font: { bold: true } });
  const second = book.getSheet(book.addSheet("Costs"));
  second.setFormula("A2", dependent);
  book.calculate();
  const names = book.sheetNames;
  const parts = unzipSync(book.saveXlsxBytes());
  sheet.free();
  second.free();
  book.free();
  const rels = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  parts[sheetPath] = strToU8(
    strFromU8(parts[sheetPath]).replace(
      "</worksheet>",
      '<legacyDrawing xmlns:r="' +
        rels +
        '" r:id="rId7"/><extLst><ext uri="extra"><meta xmlns="urn:extra" name="retained"/></ext></extLst></worksheet>'
    )
  );
  parts["xl/worksheets/_rels/sheet1.xml.rels"] = strToU8(
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId7" Type="' +
      rels +
      '/vmlDrawing" Target="../drawings/vmlDrawing1.vml"/></Relationships>'
  );
  parts["xl/drawings/vmlDrawing1.vml"] = strToU8(
    '<xml xmlns:v="urn:schemas-microsoft-com:vml"><v:shape id="retained"/></xml>'
  );
  parts["customXml/item1.xml"] = strToU8('<item xmlns="urn:extra">Retain &amp; preserve</item>');
  parts["xl/printerSettings/printerSettings1.bin"] = new Uint8Array([0, 255, 44, 9]);
  parts["[Content_Types].xml"] = strToU8(
    strFromU8(parts["[Content_Types].xml"]).replace(
      "</Types>",
      '<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/><Default Extension="bin" ContentType="application/octet-stream"/></Types>'
    )
  );
  const input = zipSync(parts);
  const store = createXlsxMemoryStore(Workbook.fromBytes(input), {}, (wb, changes) =>
    saveCellChanges(wb, input, changes, () =>
      names.map((name, i) => ({ name, path: "xl/worksheets/sheet" + (i + 1) + ".xml" }))
    )
  );
  return { input, parts, store };
}

test("cell changes keep package members and relationships, recalculate dependents and undo exactly", async (t) => {
  const { store, input, parts } = fixture();
  t.after(() => store.dispose());
  const agent = createXlsxAgent(store, { edits: "propose" });
  const result = await agent.callTool("xlsx_edit", {
    sheet: "Sheet1",
    edits: [
      { address: "A1", kind: "value", text: "23" },
      { address: "A1", kind: "fill", text: "112233" },
      { address: "A1", kind: "numberFormat", text: "0.00" },
      { address: "D3", kind: "value", text: "  <literal> & _x000A_  " },
      { address: "E3", kind: "formula", text: "=A1+1" },
      { address: "F3", kind: "value", text: "skip" },
    ],
  });
  assert.equal(result.structuredContent?.applied, 0);
  assert.deepEqual(await store.getXlsxBytes(), input);
  agent.getProposal()!.accept({ only: [0, 1, 2, 3, 4] });
  const bytes = await store.getXlsxBytes();
  const output = unzipSync(bytes);
  assert.deepEqual(Object.keys(output).sort(), Object.keys(parts).sort());
  for (const key of Object.keys(parts)) {
    if (![sheetPath, "xl/worksheets/sheet2.xml", stylesPath].includes(key))
      assert.deepEqual(output[key], parts[key], key);
  }
  const xml = strFromU8(output[sheetPath]);
  assert.match(xml, /legacyDrawing[^>]*r:id="rId7"/);
  assert.match(xml, /urn:extra/);
  assert.doesNotMatch(xml, /r="F3"/);
  const reopened = Workbook.fromBytes(bytes);
  const first = reopened.getSheet(0);
  const second = reopened.getSheet(1);
  t.after(() => {
    first.free();
    second.free();
    reopened.free();
  });
  assert.equal(first.getCellStyleAt(0, 0).font.bold, true);
  assert.equal(first.getCellStyleAt(0, 0).fill.color.hex, "FF112233");
  assert.equal(first.getFormattedValueAt(0, 0), "23.00");
  assert.equal(first.getFormattedValueAt(0, 1), "23");
  assert.equal(second.getFormattedValueAt(1, 0), "46");
  assert.equal(first.getFormattedValueAt(2, 3), "  <literal> & _x000A_  ");
  assert.equal(first.getFormattedValueAt(2, 4), "24");
  store.undo();
  assert.deepEqual(await store.getXlsxBytes(), input);
  store.redo();
  assert.deepEqual(unzipSync(await store.getXlsxBytes()), output);
});

test("dependent formula errors replace old numeric caches and recover after correction", async (t) => {
  const { store } = fixture("=12/Sheet1!B1");
  t.after(() => store.dispose());
  const { session } = createXlsxAgent(store);
  for (const [text, expected] of [["0", "#DIV/0!"], ["4", "3"]]) {
    session.edit("Sheet1", [{ address: "A1", kind: "value", text }]);
    const parts = unzipSync(await store.getXlsxBytes());
    const cell = parseWorkbookXml(strFromU8(parts["xl/worksheets/sheet2.xml"])).getElementsByTagName("c")[0];
    assert.equal(cell.getElementsByTagName("v")[0].textContent, expected);
    assert.equal(cell.getAttribute("t") ?? "n", text === "0" ? "e" : "n");
  }
});

test("formatting leaves shared strings, formula caches and other sheets intact", async (t) => {
  const { store, parts } = fixture();
  t.after(() => store.dispose());
  createXlsxAgent(store).session.edit("Sheet1", [{ address: "B1", kind: "fill", text: "ABCDE0" }]);
  const output = unzipSync(await store.getXlsxBytes());
  for (const path of Object.keys(parts))
    if (path !== sheetPath && path !== stylesPath) assert.deepEqual(output[path], parts[path]);
  const formula = (bytes: Uint8Array) =>
    parseWorkbookXml(strFromU8(bytes)).getElementsByTagName("f")[0].textContent;
  assert.equal(formula(output[sheetPath]), formula(parts[sheetPath]));
});
