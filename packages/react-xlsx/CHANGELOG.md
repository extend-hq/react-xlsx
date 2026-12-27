# Changelog

## 0.27.1

- Prefer saved formula results when opening a workbook. The viewer still uses recalculated values for missing results, time-dependent or random formulas, and workbooks that request a full recalculation or pivot refresh.
- Ignore exclamation marks in quoted text when checking formulas for missing sheets.
- Draw linear cell gradients in the same direction as Excel.
- Match Excel's icon order and arrow directions in conditional formatting. Check marks, crosses and diamonds now stay visible on white cells.

## 0.27.0

- Add `getContextMenuActions` to add your own commands to the context menu.
- Add `copyVisibleCellsOnly` to leave hidden rows and columns out of copied cells. The default still includes them, as Excel does.
- Add `getCellPreview` to show temporary cell text without changing the workbook.
- Add `applyCellEdits`, `transformWorkbook`, `revealRange` and `subscribeToRevision` to the controller, for edits made by code. Each batch is one undo step.
- Speed up worksheet editing, navigation and scrolling.
- Keep worksheets scrollable when frozen panes fill the viewport, and keep cells visible when scrolling small viewports.
- Use the published `@extend-ai/office-art` 0.3.0 and `@extend-ai/office-charts` 0.4.0 runtimes and Office Fonts 0.2.1.

## 0.26.1

- Fix a crash in Edge on macOS that closed the tab when a workbook was opened with the worker enabled. Fallback fonts now load from bytes instead of `data:` URLs.

## 0.26.0

- Add `formatDisplayedCell` to choose the text the grid shows for a cell, such as compact currency, without changing the workbook. The formatter receives the same fields as `formatCopiedCell` plus the number format code and sheet, and returns `null` or `undefined` to keep Excel's text. The custom text is used for overflow, shrink-to-fit, autofit, thumbnails, `getCellDisplayValue()`, and the default copied text. The formula bar, cell editor, conditional formatting, and XLSX export keep the stored value.
- Fix Select row, Select column, and Select all in the cell context menu, which changed the selection but left the highlight on the clicked cell.
- Press Cmd+A or Ctrl+A in the grid to select the whole sheet.

## 0.25.0

- Add `formatCopiedCell` to choose the text each copied cell puts on the clipboard, for example to copy numbers at full precision instead of as displayed. The formatter receives the displayed text, stored value, formula, position, and whether the value is a date. `copySelectionToClipboard()` and `getClipboardData()` accept a `formatCell` option for a single copy.
- Paste cells copied within the viewer with their exact values and number formats. A number displayed as `1,234.57` previously pasted as that text.
- Undo removes a number format that a paste or edit added to a cell without one.
- Read-only viewers quote copied cells that contain tabs, line breaks, or quotes, so each pastes into a single cell.

## 0.24.4

- Preserve solid conditional-format fill colors when exporting XLSX workbooks.
- Fix a calculation failure at 5,000 or more formulas in single-threaded WebAssembly.

## 0.24.3

- Right-click a hidden row or column marker and choose **Unhide** to reveal its range without moving the current selection.

## 0.24.2

- Show hidden rows and columns with a line centered on the header divider. Click the line to unhide the range in editable viewers and in read-only viewers with session visibility changes enabled.
- Customize hidden-range indicators with `renderHiddenRangeMarker` in React and vanilla JavaScript.
- Keep row and column context menus on the clicked header when a merged cell crosses the selection.

## 0.24.1

- Allow read-only viewers to opt into freezing panes and hiding or unhiding rows and columns independently. These per-sheet view changes last for the session and stay out of workbook exports.

## 0.24.0

- Add `useXlsxViewerLayout()` and matching controller commands to hide or unhide rows and columns and freeze or unfreeze panes. Layout edits support undo, redo, and XLSX export.
- Freeze panes at a selected row or column header even when the header intersects a merged cell.
- Add Excel-style row and column header menus with sizing and visibility commands. Both playgrounds include worksheet layout controls.
- Select multiple ranges with `selectRanges()` and read them through `selectionRanges`. Apply formatting across selected areas or resize multiple rows or columns in one undo step.

## 0.23.2

- Double-click a row or column header divider to fit its contents, including offscreen cells. Row autofit accounts for wrapped text at the current column widths.
- Restore the page’s text selection setting when a resize ends, the worksheet changes, or the viewer unmounts during a drag.
- Update the bundled Duke Office Charts browser runtime to 0.3.12 and Duke Office Art to 0.3.0.

## 0.23.1

- Update artwork rendering to Duke Office Art 0.2.2 and use the smaller Duke Office Charts 0.3.11 browser bundles.

## 0.23.0

- Add customizable chart and image context menus with nested chart-type choices and drawing layer commands.
- Preserve chart-type, position, size, and layer edits through undo/redo and XLSX export without rerendering unrelated charts.
- Paste browser-readable Excel charts, pictures, and artwork at the active cell, preserving chart caches and shape text; use an image fallback when editable drawing data is unavailable.
- Refresh hierarchical category labels and modern chart data from worksheet values, and deduplicate React in the playground to avoid invalid hook calls.
- Document browser-only clipboard support and its limits. Drawing Cut/Copy is unavailable; no native clipboard helpers or servers are required. Excel for Mac is verified; Windows Excel validation remains outstanding.

## 0.22.1

- Match Excel's opaque data-bar gradients, cell inset, and default length limits in the grid and thumbnails while preserving explicit length settings.
- Format imported ISO date cells using their number formats and workbook date system.
- Keep table header menus within the visible grid and share their styling with context menus.

## 0.22.0

- Add worksheet-backed pivot tables with editing, refresh, filtering, grouping, calculations, drill-through, PivotCharts, undo/redo, and XLSX import/export.
- Expose React pivot editor hooks and customizable field panes and header menus for React and vanilla JavaScript.
- Use workers by default for parsing, charts, export, and read-only queries, with automatic main-thread fallback and a complete `useWorker: false` opt-out.
- Keep worksheet images available after worker failures and preserve edited workbook data during export fallback.
- Update the bundled spreadsheet and Office rendering runtimes.
- Breaking: `getXlsxBytes()` and `exportXlsx()` now return promises and must be awaited. Self-hosted parser WASM must come from the same package version; shared table header menus also receive pivot headers.

## 0.21.0

- Add opt-in custom cell editor overlays and selection popovers for React and vanilla JavaScript, with caller-owned UI, styling, animations, and callbacks.
- Expose editor draft replacement, preview, discard, commit, focus, and cancellation commands with abort signals for asynchronous integrations.
- Add guarded custom context-menu commits and batch cell styling with a single undo step.
- Redesign the playground with Coss UI, formula and heatmap previews, and an always-visible read-only switch.

## 0.20.12

- Use data-type-neutral ascending and descending sort labels.
- Localize built-in menus, toolbar controls, status text, and accessibility labels with eight bundled languages and English fallback.
- Add partial `messages` overrides to the React and vanilla viewers and shared controllers.

## 0.20.11

- Restore table sort indicators along with row order during undo and redo.
- Preserve cell selections when opening table sort menus or sorting, including custom menus and frozen headers in the canvas renderer.

## 0.20.10

- Fix Next.js Turbopack production builds while keeping OfficeArt bundled and enabled by default.

## 0.20.8

- Add formula-aware cell editing and highlight referenced ranges while editing.
- Render drawings across frozen pane boundaries and refine chart selection and source range highlights.
- Improve canvas table header rendering and menu interaction.

## 0.20.7

- Use the published OfficeArt 0.1.3 picture renderer and chart browser 0.3.1 release.
- Render chart picture fills, picture markers, drawing overlays and supported artwork effects through the shared Rust renderer.
- Preserve chart selection when decorative effects are present, and improve radar and stock markers.
- Correct picture border dash spacing and image tile density through the shared renderer.

## 0.20.5

- Use the bundled spreadsheet font fallback for Office chart titles and labels when native fonts are unavailable.
- Update Rust Office Charts to improve title font defaults, wrapping, manual placement, and radial gradient fidelity.

## 0.20.4

- Use the updated Rust Office renderer for additional chart families and filled maps, preserving series and point selection.
- Remove JavaScript geographic rendering dependencies and bundle offline map boundaries.
- Improve chart data hydration, chartsheet rendering, and surface rendering; bundle self-contained chart types.

## 0.20.3

- Bundle the Rust Office chart runtime and WASM so consumers install only registry dependencies.

## 0.20.2

- Use the Rust Office crates by Extend and refresh the bundled WebAssembly.
