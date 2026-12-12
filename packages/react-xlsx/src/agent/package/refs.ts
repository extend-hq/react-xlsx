import { getFormulaReferences, type FormulaReference } from "../../formula-references.ts";
import { cellAddressToA1 as a1, XLSX_MAX_ROWS, XLSX_MAX_COLUMNS } from "../../range-reference.ts";
import type { XlsxCellAddress as Cell } from "../../types";
import { wbPath, type Parts } from "./xml.ts";

export const quote = (sheet: string) => "'" + sheet.replace(/'/g, "''") + "'!";
export function checked(cell: Cell) {
  if (cell.row < 0 || cell.col < 0 || cell.row >= XLSX_MAX_ROWS || cell.col >= XLSX_MAX_COLUMNS)
    throw new Error("Target outside worksheet.");
  return cell;
}
export function rewrite(
  formula: string,
  sheet: string,
  transform: (
    c: Cell,
    absolute: { row: boolean; col: boolean },
    name: string,
    end: boolean,
    reference: FormulaReference
  ) => Cell | null,
  rename?: (name: string) => string | null
) {
  let text = "=" + formula;
  for (const ref of getFormulaReferences(text, sheet).reverse()) {
    const name = ref.sheetName ?? sheet;
    const token = text.slice(ref.start, ref.end),
      prefix = token.slice(0, token.lastIndexOf("!") + 1);
    const next = rename && ref.sheetName ? rename(ref.sheetName) : name;
    const refs = token
      .slice(prefix.length)
      .split(/\s*:\s*/)
      .map((v, i) => {
        const abs = {
          row: ref.kind === "columns" || /\$\d/.test(v),
          col: ref.kind === "rows" || /^\$[a-z]/i.test(v),
        };
        const source = i ? ref.range.end : ref.range.start;
        const cell = transform({ ...source }, abs, name, !!i, ref);
        if (!cell) return "#REF!";
        const [letters, digits] = a1(checked(cell)).match(/[A-Z]+|\d+/g)!;
        return (
          (ref.kind === "rows" ? "" : (abs.col ? "$" : "") + letters) +
          (ref.kind === "columns" ? "" : (abs.row ? "$" : "") + digits)
        );
      });
    const result =
      !next || refs.includes("#REF!") ? "#REF!" : (next !== name ? quote(next) : prefix) + refs.join(":");
    text = text.slice(0, ref.start) + result + text.slice(ref.end);
  }
  return text.slice(1);
}
export function translate(formula: string, delta: Cell) {
  return rewrite(formula, "_", (cell, abs) => ({
    row: cell.row + (abs.row ? 0 : delta.row),
    col: cell.col + (abs.col ? 0 : delta.col),
  }));
}
export function formulas(
  parts: Parts,
  paths: Map<string, string>,
  fn: (formula: string, sheet: string) => string
) {
  const names = new Map([...paths].map(([name, path]) => [path, name]));
  for (const path of Object.keys(parts.files)) {
    if (path !== wbPath && !names.has(path) && !/^xl\/(charts|tables)\/[^/]+\.xml$/.test(path)) continue;
    const root = parts.get(path);
    for (const node of Array.from(root.getElementsByTagName("*"))) {
      if (
        ![
          "f",
          "formula",
          "formula1",
          "formula2",
          "definedName",
          "calculatedColumnFormula",
          "totalsRowFormula",
        ].includes(node.localName) ||
        !node.textContent
      )
        continue;
      const result = fn(node.textContent, names.get(path) ?? "");
      if (node.textContent !== result) node.textContent = result;
    }
  }
}
