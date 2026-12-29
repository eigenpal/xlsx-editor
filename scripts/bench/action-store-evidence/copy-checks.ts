// Run WorkbookClipboard and CellEditing with a live store and no mounted surface.
// A copy reads x:c (CT_Cell, ECMA-376 Part 1, 18.3.1.4) and checks its style index
// against x:cellXfs (CT_CellXfs, 18.8.10). The private paste moves the decoded x:f
// (CT_CellFormula, 18.3.1.40) and keeps literal ST_Xstring escapes (22.9.2.19).
import { EN_US } from '../../../packages/core/src/cascade/index.ts';
import type { GridPoint } from '../../../packages/core/src/contracts/index.ts';
import { CellEditing, type EditingHost } from '../../../packages/core/src/editor/cell-editing.ts';
import { WorkbookClipboard } from '../../../packages/core/src/editor/clipboard.ts';
import { ConditionalCut } from '../../../packages/core/src/editor/conditional-cut.ts';
import { FormulaCautions } from '../../../packages/core/src/editor/formula-caution.ts';
import { selectCell } from '../../../packages/core/src/editor/selection.ts';
import { attr, child, children, textOf } from '../../../packages/core/src/store/package/query.ts';
import { WorkbookDocumentStore } from '../../../packages/core/src/store/store/document-store.ts';
import type { WorkbookOp } from '../../../packages/core/src/store/store/ops.ts';
import { workbookIndex } from '../../../packages/core/src/store/workbook/workbook-index.ts';
import { consumerId, sheetXml, type StoreCase } from './kit.ts';
import { sharedBook } from './shared-checks.ts';

const site = (reader: string) =>
  consumerId('editor/clipboard.ts', 'WorkbookClipboard.#copy', `store.${reader}`, 1);
const SHEET = site('sheetIndex');
const STYLES = site('styleLists');
const COPY = ['copy', 'arrayRangesBuilds', 'sheetIndexBuilds'];
export const COPY_CONSUMERS: Readonly<Record<string, readonly string[]>> = {
  [SHEET]: COPY,
  [STYLES]: [...COPY, 'paste'],
};

const noop = () => {};
export function clipboardOf(store: WorkbookDocumentStore) {
  const cautions = new FormulaCautions();
  let active = { row: 0, col: 0 };
  const host: EditingHost = {
    target() {
      const pkg = store.package;
      const index = workbookIndex(pkg)!;
      return {
        cautions,
        store,
        pkg,
        index,
        sheet: 0,
        entry: index.sheets[0]!,
        revision: store.revision,
        selection: selectCell(0, active, []),
        focus: active,
      };
    },
    locale: () => EN_US,
    merges: () => [],
    t: (key) => key,
    viewing: () => false,
    loading: () => false,
    surface: () => null,
    cellFont: () => ({ family: 'Carlito', sizePt: 11 }),
    say: noop,
    silence: noop,
    publish: noop,
    publishDraft: noop,
    schedule: noop,
    render: noop,
    showSheet: noop,
    reveal: noop,
    moveFrom: noop,
    restore: noop,
  };
  const select = (point: GridPoint) => {
    active = point;
  };
  const edits = new CellEditing(host);
  const clipboard = new WorkbookClipboard({
    ...host,
    edits,
    select,
    announce: noop,
    repaint: noop,
    conditionalCut: new ConditionalCut(noop),
  });
  return { clipboard, select, edits };
}

// Read the destination from the XML. A private paste must write an independent formula.
function destination(store: WorkbookDocumentStore) {
  const data = child(sheetXml(store.package).root, 'x:sheetData');
  for (const row of children(data, 'x:row')) {
    for (const cell of children(row, 'x:c')) {
      if (attr(cell, 'r') !== 'E3') continue;
      const f = child(cell, 'x:f');
      return [
        textOf(f),
        attr(f, 't'),
        attr(f, 'si'),
        attr(cell, 's') ?? '0',
        textOf(child(cell, 'x:v')),
      ];
    }
  }
  return null;
}

export const INSERT: WorkbookOp = { op: 'insertRows', sheet: 'S', start: 1, count: 1 };
const UNRELATED: WorkbookOp = {
  op: 'setCellValue',
  sheet: 'S',
  ref: 'A9',
  value: { type: 'number', value: 17 },
};

export const copyRun =
  (
    col: number,
    between?: WorkbookOp,
    Store: typeof WorkbookDocumentStore = WorkbookDocumentStore
  ): StoreCase['run'] =>
  ([pkg], call) => {
    const store = new Store(pkg!);
    const { clipboard, select } = clipboardOf(store);
    const copied = call('copy', (source: GridPoint) => {
      select(source);
      return clipboard.copy();
    })({ row: 0, col });
    if (!copied.ok) return [copied.refusal.code, copied.refusal.subject, store.revision];
    if (between) {
      const change = call('transact', (op: WorkbookOp) => store.transact([op]))(between);
      if (!change.ok) throw new Error('the edit between copy and paste failed');
    }
    const before = store.package;
    const paste = call('paste', (target: GridPoint) => {
      select(target);
      return clipboard.paste(copied.content);
    });
    const result = paste({ row: 2, col: 4 });
    return [
      copied.content.text,
      result.ok ? 'ok' : [result.refusal.code, result.refusal.subject],
      store.revision,
      before === store.package,
      destination(store),
    ];
  };

const COPY_WORK = { arrayRangesBuilds: 1, arrayRangesVisits: 6, sheetIndexBuilds: 1 };
// Copy visits six cells. Each write revisits one cell in its changed row.
// The default format needs no second write. An unrelated edit adds one write.
const pasteWork = (writes: number, commits = 1) => ({
  ...COPY_WORK,
  arrayRangesVisits: 6 + writes,
  sheetIndexDeltas: writes,
  touchedPartChecks: commits,
});
const pasted = (text: string, style: string, revision = 1) => [
  text,
  'ok',
  revision,
  false,
  ['C3&"_x005F_x0041_"', null, null, style, ''],
];

export const COPY_CASES: readonly StoreCase[] = [
  {
    check: 'store.shared.copy.master',
    ids: [SHEET, STYLES],
    books: [sharedBook()],
    expected: { result: pasted('4.00', '1'), work: pasteWork(2) },
    run: copyRun(2),
  },
  {
    check: 'store.shared.copy.child',
    ids: [SHEET, STYLES],
    books: [sharedBook()],
    expected: { result: pasted('8.00', '1'), work: pasteWork(2) },
    run: copyRun(3),
  },
  {
    // The same s="1" is out of range here. Only the list of formats differs.
    check: 'store.shared.copy.missing-format',
    ids: [SHEET, STYLES],
    books: [sharedBook('missing-format')],
    expected: { result: pasted('8', '0'), work: pasteWork(1) },
    run: copyRun(3),
  },
  {
    check: 'store.shared.copy.duplicate',
    ids: [SHEET],
    books: [sharedBook('duplicate')],
    expected: { result: ['copy-unreadable-formula', 'S!D1', 0], work: COPY_WORK },
    run: copyRun(3),
  },
  {
    // Both intervening edits advance the revision. Only a reference edit expires this copy.
    check: 'store.shared.copy.unrelated',
    ids: [SHEET, STYLES],
    books: [sharedBook()],
    expected: { result: pasted('8.00', '1', 2), work: pasteWork(3, 2) },
    run: copyRun(3, UNRELATED),
  },
  {
    check: 'store.shared.copy.expired',
    ids: [SHEET],
    books: [sharedBook()],
    expected: {
      result: ['8.00', ['copy-expired', 'S!D1'], 1, true, null],
      work: { ...COPY_WORK, structureSheetVisits: 1, touchedPartChecks: 1 },
    },
    run: copyRun(3, INSERT),
  },
];
