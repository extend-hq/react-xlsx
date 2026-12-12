import { strFromU8, strToU8 } from "fflate";
import type { Workbook } from "./duke-sheets/generated/duke_sheets_wasm.js";
import {
  mergeWorkbookImageAssets,
  parseWorkbookSheets,
  type WorkbookImageAssets,
  type WorkbookImageSheetOrigin,
} from "./images";
import { pivotWorkbook } from "./pivots";
import { saveCellChanges, type CellChange } from "./cell-package";
import { decodeWorkbookArchive, takeWorkbookXmlRecords } from "./workbook-xml";

export function saveWorkbookPackage(
  workbook: Workbook,
  assets: WorkbookImageAssets | null,
  origins: Array<WorkbookImageSheetOrigin | null>
) {
  const bytes = workbook.saveXlsxBytes();
  const archive = decodeWorkbookArchive(bytes);
  const styles = archive["xl/styles.xml"];
  if (styles)
    archive["xl/styles.xml"] = strToU8(
      strFromU8(styles)
        .replace(/&amp;quot;/g, "&quot;")
        .replace(/&amp;apos;/g, "&apos;")
    );
  return mergeWorkbookImageAssets(
    bytes,
    assets,
    origins,
    archive,
    pivotWorkbook(workbook).modifiedPivotCharts()
  );
}

export function saveWorkbookEdits(workbook: Workbook, input: Uint8Array, changes: readonly CellChange[]) {
  try {
    return saveCellChanges(workbook, input, changes, parseWorkbookSheets);
  } finally {
    takeWorkbookXmlRecords();
  }
}
