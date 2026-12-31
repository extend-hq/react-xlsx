import { columnLabel, parseColumn, parseXlsxRange, XLSX_MAX_COLUMNS, XLSX_MAX_ROWS } from "./range-reference.ts";
import type { XlsxCellAddress, XlsxParsedRange } from "./types";

const REFERENCE_COLORS = ["#3472c9", "#c53645", "#9b4dbb", "#258447", "#b97812", "#16858e"];
const CELL = String.raw`\$?[A-Z]{1,3}\$?[1-9]\d{0,6}`;
const COLUMN = String.raw`\$?[A-Z]{1,3}`;
const ROW = String.raw`\$?[1-9]\d{0,6}`;
const SHEET = String.raw`(?:'(?:[^']|'')+'|[\p{L}\p{N}_\\.]+)!`;
const REFERENCE = new RegExp(
  `(?:${SHEET})?(?:${CELL}(?:\\s*:\\s*${CELL})?|${COLUMN}\\s*:\\s*${COLUMN}|${ROW}\\s*:\\s*${ROW})`,
  "iyu"
);
const NAME_CHARACTER = /[\p{L}\p{N}_.$\\]/u;

export type FormulaReference = XlsxParsedRange & {
  start: number;
  end: number;
  color: string;
};

export function getFormulaReferences(value: string, sheetName: string): FormulaReference[] {
  if (!/^[=+-]/.test(value)) return [];
  const references: FormulaReference[] = [];
  const colors = new Map<string, string>();
  let index = value.startsWith("=") ? 1 : 0;
  while (index < value.length) {
    if (value[index] === '"') {
      index += 1;
      while (index < value.length) {
        if (value[index++] === '"') {
          if (value[index] !== '"') break;
          index += 1;
        }
      }
      continue;
    }
    if (value[index] === "[") {
      let depth = 1;
      while (++index < value.length && depth) {
        if (value[index] === "[") depth += 1;
        if (value[index] === "]") depth -= 1;
      }
      while (index < value.length && /[^\s+\-*/^&=<>(),;]/.test(value[index])) index += 1;
      continue;
    }
    if (NAME_CHARACTER.test(value[index - 1])) {
      index += 1;
      continue;
    }
    REFERENCE.lastIndex = index;
    const match = REFERENCE.exec(value);
    if (match) {
      const end = index + match[0].length;
      const previous = value[index - 1];
      const next = value[end];
      const parsed = parseXlsxRange(match[0].replace(/\s*:\s*/g, ":"));
      if (parsed && !NAME_CHARACTER.test(previous) && previous !== "]" && previous !== "!"
        && previous !== ":" && (!next || (!NAME_CHARACTER.test(next) && !/[!\[]/.test(next)))
        && !/^\s*\(/.test(value.slice(end))) {
        const { range } = parsed;
        const key = `${(parsed.sheetName ?? sheetName).toLowerCase()}:${range.start.row},${range.start.col}:${range.end.row},${range.end.col}`;
        let color = colors.get(key);
        if (!color) {
          color = REFERENCE_COLORS[colors.size % REFERENCE_COLORS.length];
          colors.set(key, color);
        }
        references.push({ ...parsed, start: index, end, color });
      }
      index = end;
    } else if (value[index] === "'") {
      index += 1;
      while (index < value.length) {
        if (value[index++] === "'") {
          if (value[index] !== "'") break;
          index += 1;
        }
      }
    } else {
      index += 1;
    }
  }
  return references;
}

const WORD = String.raw`[\p{L}\p{N}_.\\]`;
/** A formula's text, names, table columns and references, so that only the last are moved. */
const MOVABLE = new RegExp(
  [
    `"(?:[^"]|"")*"`,
    // The sheet can be in another workbook ([1]Rates!A1) or a span of sheets (Jan:Mar!A1).
    String.raw`(?:(?<sheet>'(?:[^']|'')+'|(?:\[[^\]]*\])?${WORD}+(?::${WORD}+)?)!)?` +
      String.raw`(?<address>${CELL}(?::${CELL})?|${COLUMN}:${COLUMN}|${ROW}:${ROW})(?!${WORD}|[(!\[])`,
    `'(?:[^']|'')*'`,
    String.raw`\[(?:'.|[^\[\]']|\[(?:'.|[^\]'])*\])*\]`,
    String.raw`(?:${WORD}|\$)+`
  ].join("|"),
  "giu"
);

/** Moves one corner of a reference (A1, A or 1), or returns null when it leaves the sheet. */
function moveCorner(corner: string, rows: number, cols: number): string | null {
  const [, colPin, letters, rowPin, digits] = /^(\$?(?=[a-z]))?([a-z]*)(\$?)(\d*)$/i.exec(corner)!;
  let moved = "";
  if (letters) {
    const col = parseColumn(letters)! + (colPin ? 0 : cols);
    if (col < 0 || col >= XLSX_MAX_COLUMNS) return null;
    moved += `${colPin ?? ""}${columnLabel(col)}`;
  }
  if (digits) {
    const row = Number(digits) + (rowPin ? 0 : rows);
    if (row < 1 || row > XLSX_MAX_ROWS) return null;
    moved += `${rowPin}${row}`;
  }
  return moved;
}

/**
 * Moves a formula's references as Excel does when its cell is copied to another one: relative ones move by the
 * distance between the two cells, parts pinned with $ stay, and a reference that leaves the sheet becomes #REF!.
 * `moves` picks the references to move by the sheet they name (null when they name none); by default all do.
 */
export function moveFormulaReferences(
  formula: string,
  from: XlsxCellAddress,
  to: XlsxCellAddress,
  moves: (sheetName: string | null) => boolean = () => true
): string {
  const rows = to.row - from.row;
  const cols = to.col - from.col;
  if (!rows && !cols) return formula;
  return formula.replace(MOVABLE, (token: string, ...rest) => {
    const { address, sheet } = rest.at(-1) as { address?: string; sheet?: string };
    if (!address || !parseXlsxRange(address)) return token;
    if (!moves(sheet?.replace(/^'|'$/g, "").replaceAll("''", "'") ?? null)) return token;
    const corners = address.split(":").map(corner => moveCorner(corner, rows, cols));
    return corners.includes(null) ? "#REF!" : token.slice(0, -address.length) + corners.join(":");
  });
}
