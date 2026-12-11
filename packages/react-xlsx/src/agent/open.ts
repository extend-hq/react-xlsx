export async function openXlsxAgentWorkbook(
  bytes: ArrayBuffer | Uint8Array,
  options?: import("./memory.ts").XlsxMemoryOptions
) {
  const [{ getSheetsWasmModule, saveWorkbookEdits, applyWorkbookCommands }, { createXlsxMemoryStore }] =
    await Promise.all([import("@extend-ai/react-xlsx/internal"), import("./memory.ts")]);
  const { Workbook } = await getSheetsWasmModule();
  const input = bytes instanceof Uint8Array ? new Uint8Array(bytes) : new Uint8Array(bytes.slice(0));
  const workbook = Workbook.fromBytes(input);
  try {
    return createXlsxMemoryStore(
      workbook,
      options,
      (current, changes, base) => saveWorkbookEdits(current, base ?? input, changes),
      applyWorkbookCommands
    );
  } catch (error) {
    workbook.free();
    throw error;
  }
}
