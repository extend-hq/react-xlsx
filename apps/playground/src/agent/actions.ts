import { cellAddressToA1, type XlsxAgentOptions } from "@extend-ai/react-xlsx/agent";
import type { XlsxCellAddress, XlsxContextMenuContext, XlsxCustomMenuAction } from "@extend-ai/react-xlsx";

export interface WorkbookRequest {
  prompt: string;
  sheet: string;
  review?: boolean;
  readOnly?: boolean;
  allowEdit?: XlsxAgentOptions["allowEdit"];
}

export function formulaRequest(sheet: string, cell: XlsxCellAddress, instruction: string): WorkbookRequest {
  return {
    sheet,
    review: true,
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
    .map((range) => cellAddressToA1(range.start) + ":" + cellAddressToA1(range.end))
    .join(", ");
  const actions: XlsxCustomMenuAction[] = [];
  if (editingAllowed && !context.readOnly) {
    actions.push(
      {
        id: "write-formula",
        label: "Write formula",
        disabled: busy,
        run: () => start(formulaRequest(sheet, context.cell, `using ${addresses} to `), true),
      },
      {
        id: "heatmap",
        label: "Generate heatmap",
        disabled: busy,
        run: () =>
          start({
            sheet,
            review: true,
            prompt: `Apply a heatmap to numeric cells in ${addresses} on ${sheet} using fill colors.`,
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
