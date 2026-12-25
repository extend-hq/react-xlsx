export type ConditionalIcon = {
  backgroundColor?: string;
  borderColor?: string;
  color?: string;
  glyph?: string;
  rotationDeg?: number;
  shape?: "arrow";
};

// iconId 0 is the icon for the lowest threshold (the first cfvo), so every
// list below runs from the icon Excel shows for the lowest values (red or
// black) up to the one it shows for the highest values (green).
const RED_ARROW = { borderColor: "#911919", color: "#dc2626" };
const YELLOW_ARROW = { borderColor: "#855b03", color: "#ca8a04" };
const GREEN_ARROW = { borderColor: "#0f6c31", color: "#16a34a" };
const GRAY_ARROW = { borderColor: "#6b7280", color: "#9ca3af" };

// The arrow shape points left, so -90 is down, -135 is down-right, 180 is
// right, 135 is up-right and 90 is up.
const ARROW_ROTATIONS: Record<number, number[]> = {
  3: [-90, 180, 90],
  4: [-90, -135, 135, 90],
  5: [-90, -135, 180, 135, 90]
};

export function buildConditionalIcon(iconSet: string, iconId: number): ConditionalIcon | null {
  switch (iconSet) {
    case "NoIcons":
      return null;
    case "4TrafficLights": {
      const definitions = [
        { backgroundColor: "#111827", borderColor: "#6b7280" },
        { backgroundColor: "#ef4444", borderColor: "#991b1b" },
        { backgroundColor: "#facc15", borderColor: "#a16207" },
        { backgroundColor: "#22c55e", borderColor: "#166534" }
      ];
      return definitions[iconId] ?? definitions[definitions.length - 1] ?? null;
    }
    case "3TrafficLights1":
    case "3TrafficLights2": {
      const definitions = [
        { backgroundColor: "#ef4444", borderColor: iconSet === "3TrafficLights2" ? "#111827" : "#991b1b" },
        { backgroundColor: "#facc15", borderColor: iconSet === "3TrafficLights2" ? "#111827" : "#a16207" },
        { backgroundColor: "#22c55e", borderColor: iconSet === "3TrafficLights2" ? "#111827" : "#166534" }
      ];
      return definitions[iconId] ?? definitions[definitions.length - 1] ?? null;
    }
    case "4RedToBlack": {
      const definitions = [
        { backgroundColor: "#111827", borderColor: "#6b7280" },
        { backgroundColor: "#9ca3af", borderColor: "#4b5563" },
        { backgroundColor: "#fca5a5", borderColor: "#b91c1c" },
        { backgroundColor: "#ef4444", borderColor: "#991b1b" }
      ];
      return definitions[iconId] ?? definitions[definitions.length - 1] ?? null;
    }
    // Glyphs are drawn in `color` alone, so they carry their own colour.
    case "3Symbols":
    case "3Symbols2":
      return [
        { color: "#dc2626", glyph: "×" },
        { color: "#ca8a04", glyph: "!" },
        { color: "#16a34a", glyph: "✓" }
      ][iconId] ?? null;
    case "3Signs":
      return [
        { color: "#dc2626", glyph: "◆" },
        { color: "#ca8a04", glyph: "▲" },
        { backgroundColor: "#22c55e", borderColor: "#166534" }
      ][iconId] ?? null;
    default:
      if (iconSet.includes("Arrows")) {
        const rotations = ARROW_ROTATIONS[Number(iconSet[0])] ?? ARROW_ROTATIONS[5];
        const resolvedIndex = Math.min(iconId, rotations.length - 1);
        const colors = iconSet.includes("Gray")
          ? GRAY_ARROW
          : resolvedIndex === 0
            ? RED_ARROW
            : resolvedIndex === rotations.length - 1
              ? GREEN_ARROW
              : YELLOW_ARROW;
        return {
          ...colors,
          rotationDeg: rotations[resolvedIndex],
          shape: "arrow"
        };
      }

      return {
        backgroundColor: "#111827",
        borderColor: "#6b7280"
      };
  }
}
