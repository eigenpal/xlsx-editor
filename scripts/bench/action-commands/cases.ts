// The command work cases (change `workbook-action-performance`, task 4.1, design "Initial
// measurements and missing counters"): one fixed sequence of editor commands on a generated
// workbook (`workbooks.ts`), with the work of each command and an independent check of its
// result. A check runs after the measured command, outside the counters. It reads the result
// through the editor (the content and format of a selected cell, the stale state, the revision
// and the refusal) and, for the effects on the package, through a save that `saved.ts` reads
// without the engine.
//
// The sequence, with `mid` the middle row (0-based) and `n = mid + 1`:
//  1. `open`: from the bytes to the first painted sheet. Not stale.
//  2. `staleCommit`: 7123 into B{n} through the keyboard. With formulas, design D3 sets
//     `x:calcPr/@fullCalcOnLoad` (ECMA-376 Part 1, 18.2.2) and the sheet shows stale. A value edit
//     changes no formula, so the calculation chain stays (design D5).
//  3. `formulaInsert`: `=A{n}*3` into the empty F{n}. The workbook now holds a formula, so the
//     stale flag is set, and design D5 drops the calculation chain part (18.6), its workbook
//     relationship and its content type override.
//  4. `formulaUndo` and `formulaRedo`: the formula goes and comes back. Neither clears the stale
//     flag (design D3), and neither puts back a relationship or a content type override that
//     names the dropped chain (design D5).
//  5. `textInsert`: a new text into E{n+2}, a new item of the shared string table (18.4.8).
//  6. `paste`: a 2 by 3 block of numbers at A{n+5}, as text. One undo step.
//  7. `clear`: the values of the pasted block.
//  8. `font`: font size 16 on G{n}.
//  9. `columnWidth`: column G to 30 characters (18.3.1.13, `CT_Col`).
// 10. `insertColumns` and `deleteColumns` at column B, with the formula references.
// 11. `insertRows`, then `undo`, `redo` and `deleteRows` at row n+11, with the formula
//     references.
// 12. `lockedValue`, `lockedWidth` and `lockedInsert`: a value, a column width and a row insert
//     on the protected second sheet (18.3.1.85). Each is refused with `locked`, and the
//     revision stays.
// 13. `save`: the saved package holds the expected model, the untouched sheet, the stale flag,
//     no chain, the font and the width. A new editor opens the bytes and shows the same cells.
//
// `commandScenario` resolves every input of the sequence, setup selections and the checks in the
// reopened editor included, from the spec. The run dispatches only those steps, and the runner
// digests the same steps.

import {
  ActionHarness,
  measureAction,
  type ActionWork,
  type StepObserver,
} from '../action-cases/harness.ts';
import {
  defineScenario,
  ScenarioPlayer,
  type Cell,
  type EditorReads,
  type Scenario,
  type ScenarioStep,
} from '../action-cases/scenario.ts';
import { cellNumber } from '../action-cases/workbooks.ts';
import { modelDiff, readSaved, type SavedWorkbook } from './saved.ts';
import {
  CALC_CHAIN_PART,
  COMMAND_SHEET,
  LOCKED_COLS,
  LOCKED_ROWS,
  LOCKED_SHEET,
  commandModel,
  commandWorkbook,
  wrappedText,
  type CommandWorkbookSpec,
  type ModelCell,
} from './workbooks.ts';

export const COMMAND_NAMES = [
  'open',
  'staleCommit',
  'formulaInsert',
  'formulaUndo',
  'formulaRedo',
  'textInsert',
  'paste',
  'clear',
  'font',
  'columnWidth',
  'insertColumns',
  'deleteColumns',
  'insertRows',
  'undo',
  'redo',
  'deleteRows',
  'lockedValue',
  'lockedWidth',
  'lockedInsert',
  'save',
] as const;

export type CommandName = (typeof COMMAND_NAMES)[number];

/** The work of each command of one run. */
export type CommandWork = Partial<Record<CommandName, ActionWork>>;

/**
 * The route of each command: the editor entry point that the case calls, and the outcome code
 * that its check proves. The refused commands name their refusal code.
 */
export const COMMAND_ROUTES: Readonly<Record<CommandName, readonly [string, string]>> = {
  open: ['editor.load', 'ready'],
  staleCommit: ['keyboard.enter', 'value-written'],
  formulaInsert: ['editor.enter-value', 'formula-written'],
  formulaUndo: ['editor.undo', 'formula-removed'],
  formulaRedo: ['editor.redo', 'formula-restored'],
  textInsert: ['editor.enter-value', 'text-written'],
  paste: ['editor.paste', 'block-written'],
  clear: ['editor.clear-values', 'block-cleared'],
  font: ['editor.apply-format', 'font-size-set'],
  columnWidth: ['editor.set-column-width', 'width-set'],
  insertColumns: ['editor.insert-columns', 'column-inserted'],
  deleteColumns: ['editor.delete-columns', 'column-deleted'],
  insertRows: ['editor.insert-rows', 'row-inserted'],
  undo: ['editor.undo', 'row-insert-undone'],
  redo: ['editor.redo', 'row-insert-redone'],
  deleteRows: ['editor.delete-rows', 'row-deleted'],
  lockedValue: ['editor.enter-value', 'locked'],
  lockedWidth: ['editor.set-column-width', 'locked'],
  lockedInsert: ['editor.insert-rows', 'locked'],
  save: ['editor.save', 'saved-and-reopened'],
};

/** Sees each measured command: `start` before it, and `end` with its work after its check. */
export type CommandObserver = (
  name: CommandName,
  phase: 'start' | 'end',
  work?: ActionWork
) => void;

/** The options of {@link runCommandCase}. */
export interface CommandCaseOptions {
  readonly observer?: CommandObserver;
  readonly trace?: StepObserver;
  /**
   * A fault for the positive controls of the checks: the case runs no action for this command,
   * so its check must fail. Never set outside a test.
   */
  readonly skip?: CommandName;
}

/** Throws when `got` is not `want`. */
function expectValue(what: string, got: unknown, want: unknown): void {
  if (got !== want)
    throw new Error(`${what}: the result is ${JSON.stringify(got)}, not ${JSON.stringify(want)}`);
}

/** Throws when `list` is not empty. */
function expectNone(what: string, list: readonly string[]): void {
  if (list.length > 0) throw new Error(`${what}: ${list.slice(0, 5).join('; ')}`);
}

type EditResult = { ok: boolean; refusal?: { code: string } };

/** Throws when an edit result is a refusal. */
function expectDone(what: string, r: EditResult): void {
  if (!r.ok) throw new Error(`${what}: refused with ${r.refusal?.code}`);
}

const ref = (row: number, col: number): string => `${'ABCDEFGHIJ'[col]}${row + 1}`;

/** The content that the editor shows for a stored model cell. */
const shown = (cell: ModelCell | undefined): string =>
  cell === undefined ? '' : cell.formula !== undefined ? `=${cell.formula}` : cell.value!;

/** The inputs of the sequence on a workbook of `spec`, in the order of the run. */
export function commandScenario(spec: CommandWorkbookSpec): Scenario {
  const mid = Math.floor(spec.rows / 2);
  const n = mid + 1;
  const block = { row: mid + 5, col: 0 };
  const colAt = { row: mid + 20, col: 1 };
  const rowAt = { row: mid + 10, col: 0 };
  const steps: ScenarioStep[] = [
    { label: 'open', op: 'open', args: [] },
    { label: 'staleCommit', op: 'commit', args: [{ row: mid, col: 1 }, '7123'] },
    { label: 'formulaInsert', op: 'enter-value', args: [`=A${n}*3`, { row: mid, col: 5 }] },
    { label: 'formulaUndo', op: 'undo', args: [] },
    { label: 'formulaRedo', op: 'redo', args: [] },
    { label: 'textInsert', op: 'enter-value', args: ['fresh text', { row: mid + 2, col: 4 }] },
    { label: 'paste setup', op: 'select', args: [block] },
    { label: 'paste', op: 'paste', args: [{ text: '11\t12\r\n13\t14\r\n15\t16' }] },
    { label: 'clear setup', op: 'select', args: [block, { row: block.row + 2, col: 1 }] },
    { label: 'clear', op: 'clear-values', args: [] },
    { label: 'font setup', op: 'select', args: [{ row: mid, col: 6 }] },
    { label: 'font', op: 'apply-format', args: [{ fontSize: 16 }] },
    { label: 'columnWidth', op: 'set-column-width', args: [6, 6, 30] },
    { label: 'insertColumns setup', op: 'select', args: [colAt] },
    { label: 'insertColumns', op: 'insert-columns', args: [] },
    { label: 'deleteColumns setup', op: 'select', args: [colAt] },
    { label: 'deleteColumns', op: 'delete-columns', args: [] },
    { label: 'insertRows setup', op: 'select', args: [rowAt] },
    { label: 'insertRows', op: 'insert-rows', args: [] },
    { label: 'undo', op: 'undo', args: [] },
    { label: 'redo', op: 'redo', args: [] },
    { label: 'deleteRows setup', op: 'select', args: [rowAt] },
    { label: 'deleteRows', op: 'delete-rows', args: [] },
    { label: 'locked sheet', op: 'set-active-sheet', args: [1] },
    { label: 'lockedValue', op: 'enter-value', args: ['5', { row: 2, col: 2 }] },
    { label: 'lockedWidth', op: 'set-column-width', args: [1, 1, 20] },
    { label: 'lockedInsert setup', op: 'select', args: [{ row: 3, col: 0 }] },
    { label: 'lockedInsert', op: 'insert-rows', args: [] },
    { label: 'first sheet', op: 'set-active-sheet', args: [0] },
    { label: 'save', op: 'save', args: [] },
    { label: 'reopen', op: 'open-saved', args: [] },
    { label: 'reopen locked sheet', op: 'set-active-sheet', args: [1] },
    { label: 'reopen locked edit', op: 'enter-value', args: ['5', { row: 2, col: 2 }] },
  ];
  const params: Record<string, number | boolean> = {};
  for (const [key, value] of Object.entries(spec))
    if (typeof value === 'number' || typeof value === 'boolean') params[key] = value;
  return defineScenario('commands', params, steps);
}

/** The cells of a tab-separated paste, by row, with the anchor `at`. */
function pastedCells(at: Cell, text: string): { cell: Cell; value: string }[] {
  return text
    .split('\r\n')
    .flatMap((line, r) =>
      line.split('\t').map((value, c) => ({ cell: { row: at.row + r, col: at.col + c }, value }))
    );
}

/**
 * Runs the sequence on a workbook of `spec`, checks each result, and gives the work. Throws on
 * the first failed check. The setup selections, sheet switches and paints between commands run
 * outside the measured commands and outside the observer calls.
 */
export async function runCommandCase(
  spec: CommandWorkbookSpec,
  options: CommandCaseOptions = {},
  scenario: Scenario = commandScenario(spec)
): Promise<CommandWork> {
  const { observer, skip } = options;
  const bytes = commandWorkbook(spec);
  const model = commandModel(spec);
  const data = model.get(COMMAND_SHEET)! as Map<string, ModelCell>;
  const h = await ActionHarness.create();
  if (options.trace) h.observe = options.trace;
  const play = new ScenarioPlayer(scenario, h, bytes);
  const out: CommandWork = {};
  const step = (name: CommandName, action: () => void, check: () => void): void => {
    observer?.(name, 'start');
    const work = measureAction(h, name === skip ? () => {} : action);
    check();
    out[name] = work;
    observer?.(name, 'end', work);
    h.paint();
  };
  const editor: EditorReads = h.editor;
  const at = (row: number, col: number) => h.contentAt({ row, col });
  /** The format of the cell at `cell`, as the snapshot shows it after a selection. */
  const formatAt = (cell: Cell) => {
    h.contentAt(cell);
    return editor.snapshot().activeFormat;
  };
  /** The editor shows the model content of every cell of rows `from` to `to`, columns A to G. */
  const expectRows = (what: string, from: number, to: number): void => {
    for (let r = from; r <= to; r += 1)
      for (let x = 0; x < 7; x += 1)
        expectValue(`${what} ${ref(r, x)}`, at(r, x), shown(data.get(ref(r, x))));
  };
  const save = (what: string): SavedWorkbook => {
    const saved = editor.save();
    if (!saved) throw new Error(`${what}: the save was refused`);
    return readSaved(saved);
  };
  /** Dispatches a setup step outside the measured commands. */
  const setup = (label: string): void => {
    if (!play.play(label, 'select').result) throw new Error(`${label}: refused`);
  };
  try {
    await h.warm();
    observer?.('open', 'start');
    out.open = await play.open(
      'open',
      skip === 'open' ? commandWorkbook({ ...spec, rows: spec.rows + 1 }) : undefined
    );
    expectValue('open sheet', editor.snapshot().activeSheet, 0);
    expectValue('open stale', editor.snapshot().stale, false);
    expectValue('open last row', h.contentAt({ row: spec.rows, col: 0 }), '');
    expectValue('open first row', h.contentAt({ row: 0, col: 0 }), String(cellNumber(0, 0)));
    observer?.('open', 'end', out.open);
    h.paint();
    const mid = Math.floor(spec.rows / 2);
    const n = mid + 1;

    const [staleAt, staleValue] = play.peek('staleCommit', 'commit');
    step(
      'staleCommit',
      () => play.play('staleCommit', 'commit'),
      () => {
        data.set(ref(staleAt.row, staleAt.col), { value: staleValue });
        expectValue('staleCommit', at(staleAt.row, staleAt.col), staleValue);
        expectValue('staleCommit stale', editor.snapshot().stale, Boolean(spec.formulas));
        const saved = save('staleCommit');
        expectValue(
          'staleCommit fullCalcOnLoad',
          saved.calcPr.get('fullCalcOnLoad') === '1',
          Boolean(spec.formulas)
        );
        expectValue('staleCommit chain', saved.parts.has(CALC_CHAIN_PART), Boolean(spec.calcChain));
        expectValue('staleCommit chain named', saved.calcChainNamed, Boolean(spec.calcChain));
      }
    );

    const [formulaText, formulaAt] = play.peek('formulaInsert', 'enter-value');
    const formulaRef = ref(formulaAt.row, formulaAt.col);
    step(
      'formulaInsert',
      () => expectDone('formulaInsert', play.play('formulaInsert', 'enter-value').result),
      () => {
        data.set(formulaRef, { formula: formulaText.slice(1) });
        expectValue('formulaInsert', at(formulaAt.row, formulaAt.col), formulaText);
        expectValue('formulaInsert stale', editor.snapshot().stale, true);
        const saved = save('formulaInsert');
        expectValue('formulaInsert fullCalcOnLoad', saved.calcPr.get('fullCalcOnLoad'), '1');
        expectValue('formulaInsert chain', saved.parts.has(CALC_CHAIN_PART), false);
        expectValue('formulaInsert chain named', saved.calcChainNamed, false);
        // The new formula has no cached value: the editor never evaluates it.
        expectValue(
          'formulaInsert value',
          saved.sheets.get(COMMAND_SHEET)!.cells.get(formulaRef)?.value,
          undefined
        );
      }
    );

    const formulaSaved = (what: string, present: boolean): void => {
      const saved = save(what);
      const cell = saved.sheets.get(COMMAND_SHEET)!.cells.get(formulaRef);
      expectValue(`${what} formula`, cell?.formula, present ? formulaText.slice(1) : undefined);
      expectValue(`${what} fullCalcOnLoad`, saved.calcPr.get('fullCalcOnLoad'), '1');
      expectValue(`${what} chain`, saved.parts.has(CALC_CHAIN_PART), false);
      expectValue(`${what} chain named`, saved.calcChainNamed, false);
    };
    step(
      'formulaUndo',
      () => expectDone('formulaUndo', play.play('formulaUndo', 'undo').result),
      () => {
        expectValue('formulaUndo', at(formulaAt.row, formulaAt.col), '');
        expectValue('formulaUndo stale', editor.snapshot().stale, Boolean(spec.formulas));
        formulaSaved('formulaUndo', false);
      }
    );
    step(
      'formulaRedo',
      () => expectDone('formulaRedo', play.play('formulaRedo', 'redo').result),
      () => {
        expectValue('formulaRedo', at(formulaAt.row, formulaAt.col), formulaText);
        expectValue('formulaRedo stale', editor.snapshot().stale, true);
        formulaSaved('formulaRedo', true);
      }
    );

    const [freshText, textAt] = play.peek('textInsert', 'enter-value');
    step(
      'textInsert',
      () => expectDone('textInsert', play.play('textInsert', 'enter-value').result),
      () => {
        data.set(ref(textAt.row, textAt.col), { value: freshText, shared: true });
        expectValue('textInsert', at(textAt.row, textAt.col), freshText);
        expectRows('textInsert neighbours', textAt.row - 1, textAt.row + 1);
      }
    );

    const [block] = play.peek('paste setup', 'select');
    const [{ text: pasteText }] = play.peek('paste', 'paste');
    const pasted = pastedCells(block, pasteText);
    const last = pasted.at(-1)!.cell;
    setup('paste setup');
    step(
      'paste',
      () => expectDone('paste', play.play('paste', 'paste').result),
      () => {
        expectValue(
          'paste range',
          editor.snapshot().selectionRef,
          `${ref(block.row, block.col)}:${ref(last.row, last.col)}`
        );
        for (const { cell, value } of pasted)
          expectValue(`paste ${ref(cell.row, cell.col)}`, at(cell.row, cell.col), value);
        expectRows('paste neighbours', block.row - 1, block.row - 1);
        expectRows('paste neighbours', last.row + 1, last.row + 1);
      }
    );

    const [clearFrom, clearTo = clearFrom] = play.peek('clear setup', 'select');
    setup('clear setup');
    step(
      'clear',
      () => expectDone('clear', play.play('clear', 'clear-values').result),
      () => {
        for (let r = clearFrom.row; r <= clearTo.row; r += 1)
          for (let x = clearFrom.col; x <= clearTo.col; x += 1) data.delete(ref(r, x));
        expectRows('clear', clearFrom.row - 1, clearTo.row + 1);
      }
    );

    const [fontAt] = play.peek('font setup', 'select');
    const [{ fontSize }] = play.peek('font', 'apply-format');
    setup('font setup');
    step(
      'font',
      () => expectDone('font', play.play('font', 'apply-format').result),
      () => {
        expectValue('font size', formatAt(fontAt)?.fontSize, fontSize);
        expectValue(
          'font content',
          at(fontAt.row, fontAt.col),
          shown(data.get(ref(fontAt.row, fontAt.col)))
        );
        expectValue(
          'font neighbour',
          formatAt({ row: fontAt.row + 1, col: fontAt.col })?.fontSize,
          11
        );
      }
    );

    const [widthFirst, widthLast, width] = play.peek('columnWidth', 'set-column-width');
    step(
      'columnWidth',
      () => expectDone('columnWidth', play.play('columnWidth', 'set-column-width').result),
      () => {
        // `CT_Col/@min` and `@max` are 1-based column numbers.
        const min = String(widthFirst + 1);
        const max = String(widthLast + 1);
        const cols = save('columnWidth').sheets.get(COMMAND_SHEET)!.cols;
        const g = cols.filter(
          (c) => Number(c.get('min')) <= widthLast + 1 && Number(c.get('max')) >= widthFirst + 1
        );
        expectValue('columnWidth records', g.length, 1);
        expectValue('columnWidth min', g[0]!.get('min'), min);
        expectValue('columnWidth max', g[0]!.get('max'), max);
        expectValue('columnWidth width', Number(g[0]!.get('width')), width);
        expectValue('columnWidth custom', g[0]!.get('customWidth'), '1');
      }
    );

    const [colAt] = play.peek('insertColumns setup', 'select');
    const colRow = colAt.row;
    const nc = colRow + 1;
    setup('insertColumns setup');
    step(
      'insertColumns',
      () => expectDone('insertColumns', play.play('insertColumns', 'insert-columns').result),
      () => {
        expectValue('insertColumns B', at(colRow, 1), '');
        expectValue('insertColumns C', at(colRow, 2), shown(data.get(`B${nc}`)));
        expectValue('insertColumns E', at(colRow, 4), spec.formulas ? `=C${nc}*2` : '');
        expectValue('insertColumns G', at(formulaAt.row, 6), formulaText);
        expectValue('insertColumns H', at(mid, 7), shown(data.get(`G${n}`)));
      }
    );
    setup('deleteColumns setup');
    step(
      'deleteColumns',
      () => expectDone('deleteColumns', play.play('deleteColumns', 'delete-columns').result),
      () => {
        expectRows('deleteColumns', colRow - 1, colRow + 1);
        expectRows('deleteColumns', mid, mid);
      }
    );

    const [{ row: rowAt }] = play.peek('insertRows setup', 'select');
    const nr = rowAt + 1;
    const inserted = (what: string): void => {
      for (let x = 0; x < 7; x += 1) expectValue(`${what} ${ref(rowAt, x)}`, at(rowAt, x), '');
      expectValue(`${what} A${nr + 1}`, at(rowAt + 1, 0), shown(data.get(`A${nr}`)));
      expectValue(`${what} D${nr + 1}`, at(rowAt + 1, 3), spec.formulas ? `=B${nr + 1}*2` : '');
      expectValue(`${what} ${formulaRef}`, at(formulaAt.row, formulaAt.col), formulaText);
    };
    setup('insertRows setup');
    step(
      'insertRows',
      () => expectDone('insertRows', play.play('insertRows', 'insert-rows').result),
      () => inserted('insertRows')
    );
    step(
      'undo',
      () => expectDone('undo', play.play('undo', 'undo').result),
      () => {
        expectRows('undo', rowAt - 1, rowAt + 1);
        expectValue('undo stale', editor.snapshot().stale, true);
      }
    );
    step(
      'redo',
      () => expectDone('redo', play.play('redo', 'redo').result),
      () => inserted('redo')
    );
    setup('deleteRows setup');
    step(
      'deleteRows',
      () => expectDone('deleteRows', play.play('deleteRows', 'delete-rows').result),
      () => expectRows('deleteRows', rowAt - 1, rowAt + 1)
    );

    if (!play.play('locked sheet', 'set-active-sheet').result)
      throw new Error('the protected sheet did not show');
    h.paint();
    const refused = (name: CommandName, action: () => EditResult) => {
      const revision = editor.snapshot().revision;
      let code: string | undefined;
      step(
        name,
        () => {
          const r = action();
          code = r.ok ? 'done' : r.refusal?.code;
        },
        () => {
          expectValue(name, code, 'locked');
          expectValue(`${name} revision`, editor.snapshot().revision, revision);
          for (let r = 0; r < 4; r += 1)
            for (let x = 0; x < LOCKED_COLS; x += 1)
              expectValue(`${name} ${ref(r, x)}`, at(r, x), String(cellNumber(r, x)));
        }
      );
    };
    refused('lockedValue', () => play.play('lockedValue', 'enter-value').result);
    refused('lockedWidth', () => play.play('lockedWidth', 'set-column-width').result);
    setup('lockedInsert setup');
    refused('lockedInsert', () => play.play('lockedInsert', 'insert-rows').result);
    if (!play.play('first sheet', 'set-active-sheet').result)
      throw new Error('the first sheet did not show');
    h.paint();

    let saved: Uint8Array | null = null;
    observer?.('save', 'start');
    const work = measureAction(h, () => {
      if (skip !== 'save') saved = play.play('save', 'save').result;
    });
    if (!saved) throw new Error('save: refused');
    const edits: SequenceEdits = {
      font: { cell: fontAt, size: fontSize },
      width: { first: widthFirst, last: widthLast, width },
    };
    checkSaved(spec, readSaved(saved), model, edits);
    // Measure the save in the original editor. Verify its result in a fresh
    // editor before giving the caller credit for a successful round trip.
    await checkReopen(spec, saved, model, play);
    play.finish();
    out.save = work;
    observer?.('save', 'end', work);
    return out;
  } finally {
    await h.close();
  }
}

/** The format edits of the sequence that the saved package must hold. */
interface SequenceEdits {
  readonly font: { readonly cell: Cell; readonly size: number };
  readonly width: { readonly first: number; readonly last: number; readonly width: number };
}

/** The saved package holds the expected model and the effects of the sequence. */
function checkSaved(
  spec: CommandWorkbookSpec,
  saved: SavedWorkbook,
  model: ReadonlyMap<string, ReadonlyMap<string, ModelCell>>,
  edits: SequenceEdits
): void {
  for (const [name, cells] of model)
    expectNone(`save ${name}`, modelDiff(saved.sheets.get(name)!, cells));
  expectValue('save fullCalcOnLoad', saved.calcPr.get('fullCalcOnLoad'), '1');
  expectValue('save chain', saved.parts.has(CALC_CHAIN_PART) || saved.calcChainNamed, false);
  const data = saved.sheets.get(COMMAND_SHEET)!;
  const fontRef = ref(edits.font.cell.row, edits.font.cell.col);
  expectValue('save font', saved.xfFontSizes[data.cells.get(fontRef)!.style], edits.font.size);
  const { first, last, width } = edits.width;
  const g = data.cols.filter(
    (c) => c.get('min') === String(first + 1) && c.get('max') === String(last + 1)
  );
  expectValue('save width', Number(g[0]?.get('width')), width);
  // Only the font command changed a cell format: every other cell keeps its generated format.
  for (const [r, cell] of data.cells) {
    if (r === fontRef) continue;
    const want = spec.wrapEvery && r.startsWith('G') ? 1 : 0;
    expectValue(`save format ${r}`, cell.style, want);
  }
  const locked = saved.sheets.get(LOCKED_SHEET)!;
  expectValue('save protection', locked.protectedSheet, true);
  expectValue('save locked cols', locked.cols.length, 0);
}

/** A new editor opens the saved bytes and shows the model, the stale state and the protection. */
async function checkReopen(
  spec: CommandWorkbookSpec,
  bytes: Uint8Array,
  model: ReadonlyMap<string, ReadonlyMap<string, ModelCell>>,
  sequence: ScenarioPlayer
): Promise<void> {
  const h = await ActionHarness.create();
  try {
    await h.warm();
    const play = sequence.withHarness(h);
    await play.openSaved('reopen', bytes);
    const editor: EditorReads = h.editor;
    const data = model.get(COMMAND_SHEET)!;
    const mid = Math.floor(spec.rows / 2);
    expectValue('reopen stale', editor.snapshot().stale, true);
    // The first rows, the edited rows, and the last rows: each shows its model content.
    const rows = [
      0,
      1,
      mid - 1,
      mid,
      mid + 1,
      mid + 5,
      mid + 6,
      mid + 7,
      mid + 10,
      mid + 11,
      mid + 20,
      spec.rows - 1,
    ];
    for (const r of rows)
      for (let x = 0; x < 7; x += 1)
        expectValue(
          `reopen ${ref(r, x)}`,
          h.contentAt({ row: r, col: x }),
          shown(data.get(ref(r, x)))
        );
    if (spec.wrapEvery)
      expectValue('reopen wrapped', h.contentAt({ row: 0, col: 6 }), wrappedText(1));
    if (!play.play('reopen locked sheet', 'set-active-sheet').result)
      throw new Error('reopen: the protected sheet did not show');
    for (let r = 0; r < LOCKED_ROWS; r += 1)
      for (let x = 0; x < LOCKED_COLS; x += 1)
        expectValue(
          `reopen locked ${ref(r, x)}`,
          h.contentAt({ row: r, col: x }),
          String(cellNumber(r, x))
        );
    const r = play.play('reopen locked edit', 'enter-value').result;
    expectValue('reopen locked edit', r.ok ? 'done' : r.refusal?.code, 'locked');
  } finally {
    await h.close();
  }
}
