import { cellAddressToA1, type XlsxAgentOptions } from "@extend-ai/react-xlsx/agent";
import type { XlsxCellAddress, XlsxContextMenuContext, XlsxCustomMenuAction } from "@extend-ai/react-xlsx";

export interface WorkbookRequest {
  prompt: string;
  sheet: string;
  review?: boolean;
  readOnly?: boolean;
  operations?: XlsxAgentOptions["operations"];
  allowEdit?: XlsxAgentOptions["allowEdit"];
}

export function formulaRequest(sheet: string, cell: XlsxCellAddress, instruction: string): WorkbookRequest {
  return {
    sheet,
    review: true,
    operations: ["setFormula"],
    prompt: `Write a formula in ${sheet}!${cellAddressToA1(cell)} ${instruction}`,
    allowEdit: (_, edit) =>
      edit.kind === "formula" && edit.cell.row === cell.row && edit.cell.col === cell.col,
  };
}

export function worksheetActions(
  context: XlsxContextMenuContext,
  start: (request: WorkbookRequest, compose?: boolean) => void,
  editingAllowed: boolean,
  busy: boolean
): XlsxCustomMenuAction[] {
  if (context.kind !== "cell") return [];
  const sheet = context.sheetName;
  const ranges = context.selectionRanges?.length ? context.selectionRanges : [context.selection];
  const addresses = ranges
    .map(({ start, end }) => {
      const first = cellAddressToA1(start);
      const last = cellAddressToA1(end);
      return first === last ? first : first + ":" + last;
    })
    .join(", ");
  const singleCell =
    ranges.length === 1 &&
    ranges[0].start.row === ranges[0].end.row &&
    ranges[0].start.col === ranges[0].end.col;
  const actions: XlsxCustomMenuAction[] = [];
  if (editingAllowed && !context.readOnly) {
    actions.push(
      {
        id: "write-formula",
        label: "Write formula",
        disabled: busy,
        run: () =>
          start(
            formulaRequest(
              sheet,
              context.cell,
              singleCell ? "to " : `using ${addresses} (exclude the target cell) to `
            ),
            true
          ),
      },
      {
        id: "heatmap",
        label: "Generate heatmap",
        disabled: busy,
        run: () =>
          start({
            sheet,
            review: true,
            operations: ["setFill"],
            prompt: `Apply a heatmap to numeric cells in ${addresses} on ${sheet} using fill colors. Read the values first, then supply one fill edit per numeric cell.`,
            allowEdit: (_, edit) =>
              edit.kind === "fill" &&
              ranges.some(
                ({ start, end }) =>
                  edit.cell.row >= start.row &&
                  edit.cell.row <= end.row &&
                  edit.cell.col >= start.col &&
                  edit.cell.col <= end.col
              ),
          }),
      }
    );
  }
  actions.push({
    id: "explain",
    label: "Explain selection",
    disabled: busy,
    run: () =>
      start({
        sheet,
        readOnly: true,
        prompt: `Explain the values and formulas in ${addresses} on ${sheet}.`,
      }),
  });
  return actions;
}
