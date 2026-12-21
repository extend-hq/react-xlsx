import { loadOfficeFonts } from "@extend-ai/office-fonts";

export async function loadSpreadsheetFonts(families: Iterable<string>, target?: Document): Promise<void> {
  await loadOfficeFonts(target, families).catch(() => undefined);
}
