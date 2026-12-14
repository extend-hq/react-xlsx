export function minimumVisibleExtent(minimum: number, sortedHidden: readonly number[] | undefined, maximum: number) {
  if (!sortedHidden?.length || sortedHidden.length === maximum) return minimum;
  let extent = minimum;
  for (const index of sortedHidden) {
    if (index >= extent || extent >= maximum) break;
    extent++;
  }
  return extent;
}

export function growScrollDisplayLimit(
  current: number,
  growth: number,
  maximum: number,
  readOnly: boolean
): number {
  const nextLimit = current + growth;
  return readOnly ? Math.max(current, Math.min(maximum, nextLimit)) : nextLimit;
}

export function resolveCanvasScrollAxis(viewportSize: number, frozenEnd: number) {
  const size = Math.max(0, viewportSize - frozenEnd);
  const buffer = Math.min(480, size);
  // Schedule a repaint while the translated canvas still covers the viewport.
  const syncThreshold = buffer > 0 ? buffer * 0.8 : Infinity;
  return { size, buffer, syncThreshold };
}

export type RowWindow = { startRow: number; endRow: number };

// Frozen rows and the scroll position can be far apart in worksheet coordinates.
export function viewportRowWindows(sortedRows: readonly number[], overscan: number) {
  const windows: RowWindow[] = [];
  for (const row of sortedRows) {
    const startRow = Math.max(0, row - overscan);
    const endRow = row + overscan;
    const last = windows.at(-1);
    if (last && startRow <= last.endRow + 1) {
      last.endRow = endRow;
    } else {
      windows.push({ startRow, endRow });
    }
  }
  return windows;
}

export function coversRows(windows: readonly RowWindow[], start: number, end = start) {
  return windows.some(({ startRow, endRow }) => startRow <= start && endRow >= end);
}
