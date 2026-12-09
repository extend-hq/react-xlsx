import { loadOfficeFonts, OFFICE_FALLBACK_FONT } from "@extend-ai/office-fonts";
import { decodeBase64FontSource } from "./font-data-url";

export const SPREADSHEET_FALLBACK_FONT = OFFICE_FALLBACK_FONT;

let workerFontTarget: Document | undefined;

// Edge on macOS crashes the renderer when a worker builds a FontFace from a data: URL, so workers pass the bytes instead.
function getWorkerFontTarget(): Document | undefined {
  if (typeof FontFace === "undefined" || !("fonts" in globalThis)) return undefined;
  workerFontTarget ??= {
    fonts: (globalThis as unknown as { fonts: FontFaceSet }).fonts,
    defaultView: {
      FontFace: class extends FontFace {
        constructor(family: string, source: string | BufferSource, descriptors?: FontFaceDescriptors) {
          super(family, typeof source === "string" ? decodeBase64FontSource(source) ?? source : source, descriptors);
        }
      }
    }
  } as unknown as Document;
  return workerFontTarget;
}

export async function loadSpreadsheetFonts(families: Iterable<string>): Promise<void> {
  const target = typeof document === "undefined" ? getWorkerFontTarget() : document;
  await loadOfficeFonts(target, families).catch(() => undefined);
}
