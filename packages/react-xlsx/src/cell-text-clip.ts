import { localizeFormattedNumber } from "./number-locale.ts";

export interface CellTextClipOverscan {
  horizontal: number;
  vertical: number;
}

/** Only General can change precision to fit. Explicit formats must stay intact. */
export function fitNumericCellText(
  text: string,
  width: number,
  measure: (text: string) => number,
  generalValue?: number,
  locale = "en-US"
): string {
  if (!text || measure(text) <= width) return text;

  if (generalValue !== undefined && Number.isFinite(generalValue)) {
    const localize = (value: string) => localizeFormattedNumber(value, undefined, locale);
    if (!/[eE]/.test(text) && !Number.isInteger(generalValue)) {
      const decimals = text.match(/\D(\d+)$/)?.[1].length ?? 0;
      for (let places = Math.min(decimals - 1, 10); places >= 0; places--) {
        const rounded = Number(generalValue.toFixed(places));
        if (rounded === 0) break;
        const candidate = localize(String(rounded));
        if (measure(candidate) <= width) return candidate;
      }
    }
    // General uses up to six significant digits in scientific notation.
    for (let places = 5; places >= 0; places--) {
      const [mantissa, exponent] = generalValue.toExponential(places).split("e");
      const candidate = localize(`${Number(mantissa)}E${exponent[0]}${exponent.slice(1).padStart(2, "0")}`);
      if (measure(candidate) <= width) return candidate;
    }
  }

  const hashWidth = measure("#");
  const count = hashWidth > 0 ? Math.floor(width / hashWidth) : 1;
  return "#".repeat(Math.max(1, Math.min(count, 1024)));
}

export function resolveCellTextClipOverscan(
  overscan: number,
  usesWrappedText: boolean
): CellTextClipOverscan {
  return {
    horizontal: overscan,
    vertical: usesWrappedText ? 0 : overscan
  };
}
