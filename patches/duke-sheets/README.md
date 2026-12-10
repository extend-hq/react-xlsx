# Bundled spreadsheet parser

The package builds DukeSheets from upstream commit `76f1722e7e101528b31ec224c742a42b0ff57064` with the patches below. This revision uses serial formula calculation on single-threaded WASM and preserves solid conditional-format fill colors on XLSX export. Run `pnpm build:duke-sheets` with Rust's `wasm32-unknown-unknown` target and `wasm-pack` installed. The script creates a temporary checkout, verifies and applies the patches, builds with the locked dependencies, and records output hashes. Ordinary package builds verify those hashes and bundle the generated runtime.

Patches apply in filename order. `viewer.patch` supplies the viewer integration; `worksheet-pivots.patch` adds the native pivot model, cache and aggregation operations, GETPIVOTDATA evaluation, PivotChart bindings, XLSX import/export, and JavaScript APIs. Pivot metadata and saved package state participate in the same model snapshots as other workbook features. Native pivot changes must be regenerated against the viewer-patched upstream tree, then rebuilt through this script; do not edit generated bindings independently.

`xlsx-iso-dates.patch` imports cells explicitly marked `t="d"` as serial date/time values, including formula caches, so their existing number formats apply. It supports extended calendar dates, times, and datetimes with fractional seconds and an optional trailing `Z`, using the workbook's 1900/1904 date system. Invalid values retain the reader's text fallback. `iso-date-cells.test.ts` exercises the generated WASM through both import entry points.

The patch exposes rich-text runs, preserves the archive entries inflated by the native reader, and provides a Rust XML decoder for viewer metadata. ZIP inflation and XML tokenization run in the worker. Existing feature projections for styles, conditional formatting, charts, drawings, images, controls, and round-trip preservation consume the decoded tree in that worker. They remain TypeScript so that this change retains the viewer's existing interpretation of those features.

Editable workbooks cross the worker boundary as a binary model snapshot. Restoring that model does not reopen or parse the source spreadsheet. Snapshots include the native model and round-trip style/theme state; they are internal to this exact runtime build and are not a persistent interchange format. Export runs in the worker, including merging original drawing parts and edited XML. Browser rendering and editing of the hydrated model remain on the main thread.

`z-worksheet-autofit.patch` adds sparse reads for resizing. The viewer can fetch one row or column for autofit, or just the wrapped and multiline cells needed by automatic row height. The batches include the numeric values used to localize already formatted display text.

`zz-worksheet-layout.patch` exposes sparse hidden row and column indices, range visibility edits, and freeze boundaries. Hiding a column preserves its custom or inherited width through export.

To update upstream, update the commit in `scripts/duke-sheets-provenance.mjs`, rebase the patch, rebuild, and validate workbook features, rich-text rendering, editing, undo, and export before publishing. Generated bindings, WASM, provenance, and the upstream license are checked in together.
