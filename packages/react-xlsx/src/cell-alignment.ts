import type { Worksheet } from "./duke-sheets/generated/duke_sheets_wasm.js";

export type CellGeneralAlignment = "left" | "center" | "right";

export function getCellValueInfo(worksheet: Worksheet, row: number, col: number): {
  generalAlignment: CellGeneralAlignment;
  numericValue?: number;
} {
  const value = worksheet.getCalculatedValueAt(row, col);
  try {
    if (value.is_number) return { generalAlignment: "right", numericValue: value.asNumber() };
    if (value.is_boolean || value.is_error) return { generalAlignment: "center" };
    return { generalAlignment: "left" };
  } finally {
    value.free();
  }
}
