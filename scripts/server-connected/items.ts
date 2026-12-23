// The synthetic workbook of the connected example. It has the cells, formulas and manual
// calculation of the item workbook (`scripts/fixtures/items-catalog.ts`). It also shows the
// headings and gridlines, so a user can find B2 and D4 (x:sheetView, CT_SheetView,
// showRowColHeaders and showGridLines, ECMA-376 Part 1, 18.3.1.87). The fixture builder sets the
// print flags to the same values (x:printOptions, CT_PrintOptions, 18.3.1.70).
//
// The committed item workbook hides both. The supervised checks pin its bytes, so this example
// builds its own copy and pins that. No path, upload or browser value reaches this module.
import { createHash } from 'node:crypto';
import { readZip } from '../../packages/ooxml-core/src/zip';
import { writeZipEntriesSteps } from '../../packages/ooxml-core/src/zip-write';
import { buildXlsx } from '../fixtures/builder';
import { itemsWorkbook } from '../fixtures/items-catalog';

export const CONNECTED_INPUT = Object.freeze({
  sha256: '44058f0c16c2a2a633a9316a89f0ca6b1fdbadc873f2bea5b0fef69e557eb4c2',
  maxBytes: 64 * 1024,
});

/** Build the workbook. The bytes are the same in every time zone. */
export function buildConnectedInput(): Uint8Array {
  const workbook = itemsWorkbook();
  const built = readZip(
    buildXlsx({
      ...workbook,
      sheets: workbook.sheets.map((sheet) => ({ ...sheet, headings: true, gridLines: true })),
    })
  );
  if (!built.ok) throw new Error('connected workbook');
  // A ZIP entry stores a local time. `buildXlsx` uses a fixed UTC instant, so its bytes change
  // with the time zone of the host. Write the entries again at a fixed local time.
  const entries = new Map([...built.entries].map(([part, data]) => [part.slice(1), data]));
  const steps = writeZipEntriesSteps(entries, new Date(1980, 0, 2, 12));
  let step = steps.next();
  while (!step.done) step = steps.next();
  return step.value;
}

/** True when `bytes` are the pinned workbook: a byte array within the bound, with its digest. */
export function isConnectedInput(bytes: unknown): bytes is Uint8Array {
  if (!(bytes instanceof Uint8Array) || bytes.byteLength > CONNECTED_INPUT.maxBytes) return false;
  return createHash('sha256').update(bytes).digest('hex') === CONNECTED_INPUT.sha256;
}

/** A new copy of the pinned workbook, or null when the build differs from the pin. */
export function connectedInput(): Uint8Array | null {
  const bytes = buildConnectedInput();
  return isConnectedInput(bytes) ? bytes : null;
}
