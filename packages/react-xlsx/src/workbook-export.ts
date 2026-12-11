import { strFromU8, strToU8 } from "fflate";
import type { Workbook } from "./duke-sheets/generated/duke_sheets_wasm.js";
import { mergeWorkbookImageAssets, parseWorkbookImageAssets, revokeWorkbookImageAssets, type WorkbookImageAssets, type WorkbookImageSheetOrigin } from "./images";
import { pivotWorkbook } from "./pivots";
import { decodeWorkbookArchive, takeWorkbookXmlRecords } from "./workbook-xml";

export function saveWorkbookPackage(
  workbook: Workbook,
  assets: WorkbookImageAssets | null,
  origins: Array<WorkbookImageSheetOrigin | null>
) {
  const bytes = workbook.saveXlsxBytes();
  const archive = decodeWorkbookArchive(bytes);
  const styles = archive["xl/styles.xml"];
  if (styles) archive["xl/styles.xml"] = strToU8(strFromU8(styles).replace(/&amp;quot;/g, "&quot;").replace(/&amp;apos;/g, "&apos;"));
  return mergeWorkbookImageAssets(bytes, assets, origins, archive, pivotWorkbook(workbook).modifiedPivotCharts());
}

export async function retainWorkbookPackage(bytes: Uint8Array, workbook: Workbook) {
  try {
    const assets = await parseWorkbookImageAssets(bytes, workbook);
    revokeWorkbookImageAssets(assets);
    return (current: Workbook) => {
      try {
        return saveWorkbookPackage(current, assets, assets.sheetOrigins);
      } finally {
        takeWorkbookXmlRecords();
      }
    };
  } finally {
    takeWorkbookXmlRecords();
  }
}
