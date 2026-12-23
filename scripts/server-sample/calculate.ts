// Calculate one fixed synthetic workbook on the server.
//
// The worksheet `Items` has two lines, 2 x 5 and 3 x 7, and a total. A caller chooses one of
// seven quantities for B2. This path has no worker isolation. Never accept workbook data or
// formulas from the request.
//
// The workbook has manual calculation (x:calcPr, CT_CalcPr, ECMA-376 Part 1, 18.2.2,
// ST_CalcMode, 18.18.4). Only an explicit request evaluates D2, D3 and D4 (x:f,
// CT_CellFormula, 18.3.1.40, SUM, 18.17.7.306). The save writes each result to x:v
// (ST_Xstring, 18.3.1.96) and keeps the formula in x:c (CT_Cell, 18.3.1.4).
import { GraphBudget } from '../../packages/server/src/workbook-calculation/budget';
import { validateCalculationRequest } from '../../packages/server/src/workbook-calculation/request/validate';
import { WriterCalculation } from '../../packages/server/src/workbook-calculation/writer';
import type { SessionGeneration } from '../../packages/server/src/workbook-command/types';
import { createResultLedger } from '../../packages/server/src/workbook-results/ledger';
import { saveWorkbookCopy } from '../../packages/server/src/workbook-save/save-copy';
import { openWriter } from '../../packages/server/src/workbook-writer/writer';
import { buildXlsx } from '../fixtures/builder.ts';
import { ITEMS_CALC_PR, ITEMS_SHEET, itemsWorkbook } from '../fixtures/items-catalog.ts';

export const QUANTITIES = [0, 1, 2, 3, 4, 6, 10] as const;
const FORMULAS = 3;
/** Ceilings far above the work of three formulas, and far below the limits of a session. */
const WORK = { formulas: 64, codeUnits: 1024, references: 256, visits: 4096 };
const MAX_OUTPUT_BYTES = 64 * 1024;

const failed = (stage: 'open' | 'edit' | 'calculation' | 'save') =>
  new Error(`The sample ${stage} failed.`);

/** The workbook with its stored total of 31. This evaluates no formula. */
export function storedSample(): Uint8Array {
  const workbook = itemsWorkbook();
  // Show the headings and gridlines so the reader can find B2 and D4. The fixture builder also
  // sets the print flags (x:sheetView, CT_SheetView, ECMA-376 Part 1, 18.3.1.87,
  // and x:printOptions, CT_PrintOptions, 18.3.1.70).
  return buildXlsx({
    ...workbook,
    sheets: workbook.sheets.map((sheet) => ({ ...sheet, headings: true, gridLines: true })),
  });
}

/** A new workbook with `quantity` in B2 and calculated totals. Each call owns all of its state. */
export async function calculateSample(quantity: number): Promise<Uint8Array> {
  // `Object.is` converts no type and refuses negative zero.
  if (!QUANTITIES.some((allowed) => Object.is(allowed, quantity)))
    throw new RangeError(`quantity must be one of ${QUANTITIES.join(', ')}`);

  const opened = openWriter(storedSample(), 1, { maxOps: 1 });
  if (!opened.ok) throw failed('open');
  const { writer } = opened;
  try {
    const edit = writer.prepare({
      kind: 'edit',
      baseRevision: writer.revision,
      ops: [
        {
          op: 'setCellValue',
          sheet: ITEMS_SHEET,
          ref: 'B2',
          value: { type: 'number', value: quantity },
        },
      ],
      selectionBefore: null,
      selectionAfter: null,
    });
    if (!edit.ok || !writer.commit(edit.ticket, { sequence: 1 }).ok) throw failed('edit');

    const view = writer.view();
    if (!view) throw failed('edit');
    const made = createResultLedger({
      generation: 'sample' as SessionGeneration,
      writerToken: 1,
      view,
    });
    if (!made.ok) throw failed('calculation');
    const { ledger } = made;
    const engine = new WriterCalculation(writer, ledger);
    try {
      const asked = validateCalculationRequest({
        scope: { kind: 'full' },
        revision: writer.revision,
        job: 'explicit',
        mode: ITEMS_CALC_PR.calcMode,
      });
      if (!asked.ok) throw failed('calculation');
      // No formula here reads the clock, so a fixed instant keeps the output deterministic.
      const run = engine.run(asked.request, new GraphBudget(WORK), 0);
      let step = run.next();
      while (!step.done) step = run.next();
      const result = step.value;
      if (!result.ok || result.diagnostic || result.counts.current !== FORMULAS)
        throw failed('calculation');

      const saved = saveWorkbookCopy(
        writer,
        ledger,
        { kind: 'after-calculation', unattended: true },
        { maxOutputBytes: MAX_OUTPUT_BYTES }
      );
      if (!saved.ok || saved.incomplete !== false || saved.written !== FORMULAS)
        throw failed('save');
      return saved.bytes;
    } finally {
      engine.dispose();
      ledger.dispose();
    }
  } finally {
    writer.dispose();
  }
}
