import type { CellGeneralAlignment } from "./cell-alignment";

// Excel's default palette, [Color1] to [Color56]. The first eight also have names.
const PALETTE = (
  "000000 ffffff ff0000 00ff00 0000ff ffff00 ff00ff 00ffff 800000 008000 000080 808000 800080 008080 c0c0c0 808080 "
  + "9999ff 993366 ffffcc ccffff 660066 ff8080 0066cc ccccff 000080 ff00ff ffff00 00ffff 800080 800000 008080 0000ff "
  + "00ccff ccffff ccffcc ffff99 99ccff ff99cc cc99ff ffcc99 3366ff 33cccc 99cc00 ffcc00 ff9900 ff6600 666699 969696 "
  + "003366 339966 003300 333300 993300 993366 333399 333333"
).split(" ");
const NAMES = ["black", "white", "red", "green", "blue", "yellow", "magenta", "cyan"];

type Section = { color?: string; matches?: (value: number) => boolean; isText?: boolean };

const parsedFormats = new Map<string, Section[]>();

function parseCondition(token: string): Section["matches"] {
  const match = /^(<=|>=|<>|<|>|=)\s*(-?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?)$/i.exec(token);
  if (!match) return undefined;
  const limit = Number(match[2]);
  switch (match[1]) {
    case "<": return value => value < limit;
    case "<=": return value => value <= limit;
    case ">": return value => value > limit;
    case ">=": return value => value >= limit;
    case "=": return value => value === limit;
    default: return value => value !== limit;
  }
}

function parseSections(format: string): Section[] {
  const cached = parsedFormats.get(format);
  if (cached) return cached;
  const sections: Section[] = [{}];
  // Quoted text and characters after \, _ or * are shown or skipped as they are, so a ; or [ there means nothing.
  for (const [token] of format.matchAll(/"[^"]*"?|[\\_*][^]|\[[^\]]*\]|[;@]/g)) {
    const section = sections[sections.length - 1]!;
    if (token === ";") {
      sections.push({});
    } else if (token === "@") {
      section.isText = true;
    } else if (token.startsWith("[")) {
      const name = token.slice(1, -1).trim().toLowerCase();
      const color = PALETTE[NAMES.indexOf(name)] ?? PALETTE[Number(/^color\s*(\d+)$/.exec(name)?.[1]) - 1];
      if (color) section.color ??= `#${color}`;
      else section.matches ??= parseCondition(name);
    }
  }
  if (sections[3]) sections[3].isText = true;
  if (parsedFormats.size >= 500) parsedFormats.clear();
  parsedFormats.set(format, sections);
  return sections;
}

function sectionForNumber(sections: Section[], value: number): Section | undefined {
  const [first, second, third] = sections.filter(section => !section.isText);
  if (!first) return undefined;
  if (!second) return !first.matches || first.matches(value) ? first : undefined;
  if (!first.matches && !second.matches) {
    return value < 0 ? second : value === 0 && third ? third : first;
  }
  if (first.matches ? first.matches(value) : value > 0) return first;
  if (!third) return !second.matches || second.matches(value) ? second : undefined;
  return (second.matches ? second.matches(value) : value < 0) ? second : third;
}

/** The colour that a number format such as `0;[Red]-0` gives a number, or a text (null), if any. */
export function resolveNumberFormatColor(format: string | null | undefined, value: number | null): string | undefined {
  if (!format?.includes("[")) return undefined;
  const sections = parseSections(format);
  return (value === null ? sections.find(section => section.isText) : sectionForNumber(sections, value))?.color;
}

/**
 * Puts the colour of a cell's number format over its font colour, as Excel does.
 * A conditional format that sets a font colour keeps it.
 */
export function applyNumberFormatColor(
  style: Record<string, unknown> | null,
  conditionalStyle: Record<string, unknown> | null | undefined,
  format: unknown,
  value: { generalAlignment?: CellGeneralAlignment; numericValue?: number | null } | null | undefined
): Record<string, unknown> | null {
  const isText = value?.numericValue == null;
  if (!value || (isText && value.generalAlignment !== "left")) return style;
  if ((conditionalStyle?.font as { color?: unknown } | undefined)?.color) return style;
  const rgb = resolveNumberFormatColor(
    (format as { formatString?: string } | null | undefined)?.formatString,
    isText ? null : value.numericValue!
  );
  return rgb ? { ...style, font: { ...style?.font as Record<string, unknown> | undefined, color: { rgb } } } : style;
}
