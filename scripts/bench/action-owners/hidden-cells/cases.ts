// Each reader runs on two layouts of one generated sheet, and each answer is fixed here. The
// control runs the same action where other lines are hidden: a reader that ignores
// `x:row/@hidden` or `x:col/@hidden` (ECMA-376 Part 1, 18.3.1.73 and 18.3.1.13) gives the answer of
// the control, so it cannot give both. A workbook that is edited is saved and opened again.
import { buildXlsx, c, row } from '../../../fixtures/builder.ts';
import {
  attr,
  child,
  formatCellRef,
  parseCellRef,
} from '../../../../packages/core/src/store/index.ts';
import type { GridRange, GridSelection } from '../../../../packages/core/src/contracts/index.ts';
import { EN_US } from '../../../../packages/core/src/cascade/index.ts';
import { entryRefusal } from '../../../../packages/core/src/editor/hidden-refusals.ts';
import { editorDecimalStep } from '../../../../packages/core/src/editor/decimal-selection.ts';
import {
  selectionClearOps,
  selectionFormatOps,
  shownCheck,
  shownClearRefusals,
  shownFormatRefusal,
} from '../../../../packages/core/src/editor/selection-ranges.ts';
import {
  anyShown,
  cellShown,
  clearManyOps,
  clearRangesOps,
  hiddenValueIn,
  shownOf,
  shownRuns,
} from '../../../../packages/core/src/editor/shown-cells.ts';
import type { EditResult } from '../../../../packages/core/src/editor/cell-input.ts';
import { clipboardOf } from '../../../../packages/core/src/editor/clipboard.ts';
import { arrayFormulaWhere } from '../../../../packages/core/src/store/store/cells.ts';
import { wrappedValueCell } from '../../../../packages/core/src/store/store/clear-range.ts';
import { sheetLocks } from '../../../../packages/core/src/store/store/sheet-protection.ts';
import { loaded, unpack } from '../connection-reads/fixture.ts';
import type { Site } from './sites.ts';

/** The hidden lines of a generated sheet, 1-based as in the file. */
interface Layout {
  readonly rows?: readonly number[];
  readonly cols?: readonly number[];
  readonly merges?: readonly string[];
  readonly blank?: boolean;
  /** A range with an array formula, and a cell with its value in `mc:AlternateContent` only. */
  readonly array?: string;
  readonly wrapped?: string;
  /** The number of rows, 7 when absent, and whether the sheet is protected. */
  readonly count?: number;
  readonly locked?: boolean;
  /** The cells that are not locked (`x:protection/@locked`, 18.8.33), and the cells that are absent. */
  readonly open?: readonly string[];
  readonly empty?: readonly string[];
  /** The active cell that the file states (`x:selection/@activeCell`, 18.3.1.78). */
  readonly active?: string;
}

/** Rows 3 to 5 hidden, as a filter leaves them. */
const ROWS: Layout = { rows: [3, 4, 5] };
/** Column B hidden, as a user leaves it. */
const COLUMN: Layout = { cols: [2] };
const NONE: Layout = {};
/** 70 rows with every second one hidden: the shown rows are 35 parts. */
const EVEN = Array.from({ length: 35 }, (_, i) => 2 * i + 2);

const WRAPPED =
  '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" ' +
  'xmlns:x14="urn:example:x14"><mc:Choice Requires="x14"><v>5</v></mc:Choice></mc:AlternateContent>';

const OPEN =
  '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyProtection="1"><protection locked="0"/></xf>';

/** Rows of four numbers. Columns A and D have a number format with two decimals. */
export function book(layout: Layout): Uint8Array {
  const { rows = [], cols = [], merges = [], blank = false, array, wrapped } = layout;
  const { count = 7, locked = false, open = [], empty = [], active } = layout;
  const letters = ['A', 'B', 'C', 'D'];
  const cells = (r: number) =>
    letters.map((col, i) => {
      const ref = col + r;
      if (array?.split(':')[0] === ref)
        return `<c r="${ref}"><f t="array" ref="${array}">A1:A2</f><v>1</v></c>`;
      if (empty.includes(ref)) return '';
      if (open.includes(ref)) return c(ref, r * 10 + i, { s: 2 });
      if (wrapped === ref) return `<c r="${ref}">${WRAPPED}</c>`;
      return c(ref, r * 10 + i, i % 3 === 0 ? { s: 1 } : {});
    });
  return buildXlsx({
    sheets: [
      {
        name: 'Beds',
        cols: cols.length
          ? `<cols>${cols.map((n) => `<col min="${n}" max="${n}" width="9" hidden="1"/>`).join('')}</cols>`
          : undefined,
        rows: Array.from({ length: count }, (_, i) => i + 1)
          .map((r) => row(r, blank ? [] : cells(r), rows.includes(r) ? 'hidden="1"' : ''))
          .join(''),
        merges,
        ...(active
          ? { viewChildren: `<selection activeCell="${active}" sqref="${active}"/>` }
          : {}),
        ...(locked ? { beforeMerges: '<sheetProtection sheet="1"/>' } : {}),
      },
    ],
    styles: {
      cellXfs: [
        '<xf numFmtId="2" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>',
        ...(open.length > 0 ? [OPEN] : []),
      ],
    },
  });
}

type Handle = Awaited<ReturnType<typeof loaded>>;

const rangeOf = (ref: string): GridRange => {
  const [start, end = start] = ref.split(':').map(parseCellRef);
  if (!start || !end) throw new Error('range');
  return { start: { row: start.row, col: start.col }, end: { row: end.row, col: end.col } };
};
const refOf = ({ start, end }: GridRange) => {
  const [a, b] = [formatCellRef(start), formatCellRef(end)];
  return a === b ? a : `${a}:${b}`;
};
const refsOf = (s: GridSelection) => (s.ranges ?? [s.range]).map(refOf).join(' ');
const selected = (ref: string): GridSelection => {
  const range = rangeOf(ref);
  return { sheetIndex: 0, active: range.start, anchor: range.start, range };
};
const pick = ({ editor }: Handle, ref: string) => {
  const { start, end } = rangeOf(ref);
  editor.select(start, end);
};

/** The value and format of each cell of a workbook, by reference. */
function cellsOf(bytes: Uint8Array): Map<string, string> {
  const out = new Map<string, string>();
  for (const cell of unpack(bytes).sheet.cells.values()) {
    const v = child(cell.el, 'x:v')?.children[0];
    out.set(
      formatCellRef(cell),
      `${v?.type === 'text' ? v.value : ''}|${attr(cell.el, 's') ?? '0'}`
    );
  }
  return out;
}

/** Run an edit: its refusal, or the cells that differ in the saved workbook. */
function edited(h: Handle, before: Uint8Array, run: () => EditResult) {
  const r = run();
  const saved = h.editor.save();
  if (!saved) throw new Error('save');
  const [a, b] = [cellsOf(before), cellsOf(saved)];
  const changed = [...new Set([...a.keys(), ...b.keys()])]
    .filter((ref) => a.get(ref) !== b.get(ref))
    .sort();
  return {
    refusal: r.ok ? null : r.refusal.code,
    subject: r.ok ? null : (r.refusal.subject ?? null),
    changed: changed.join(' '),
  };
}

/** Copy `from`, paste it at `to`, and say whether the copy still waits with its outline. */
function copied(h: Handle, before: Uint8Array, from: string, to: string) {
  pick(h, from);
  const copy = h.editor.copy();
  if (!copy.ok) throw new Error('copy');
  pick(h, to);
  const result = edited(h, before, () => h.editor.paste(copy.content));
  return { ...result, waits: clipboardOf(h.editor)?.pendingToken() === copy.content.token };
}

/** One part of a sheet for each range. */
const partsOf = (refs: readonly string[]) =>
  refs.map(rangeOf).map(({ start, end }) => ({
    rows: [{ first: start.row, last: end.row }],
    cols: [{ first: start.col, last: end.col }],
    anchors: [],
  }));

type Action = (h: Handle, bytes: Uint8Array, args: readonly string[]) => object;

/** The first array range that holds a row, 1-based. */
const arrayAt: Action = (_h, bytes, [row]) => {
  const at = Number(row) - 1;
  const found = arrayFormulaWhere(
    unpack(bytes).part,
    ([top, , bottom]) => top <= at && at <= bottom
  );
  return { array: found ?? null };
};

/** The locked cells among some cells, or null for a sheet that is not protected. */
const locksAt: Action = ({ target }, bytes, refs) => {
  const { part, sheet } = unpack(bytes);
  const locks = sheetLocks(target.pkg, part, sheet);
  const locked = refs.filter((ref) => {
    const { start } = rangeOf(ref);
    return locks?.at(start.row, start.col);
  });
  return { locked: locks && locked.join(' ') };
};

/** The active cell of the sheet after the open. */
const openedAt: Action = ({ editor }) => ({ active: editor.snapshot().activeCell?.ref ?? null });

const paste: Action = (h, bytes, [from, to]) => copied(h, bytes, from!, to!);

const ACTIONS: Readonly<Record<Site, Action>> = {
  pasteBefore: paste,
  pasteAfter: paste,
  cellsIn: paste,
  place: (h, bytes, [to, text]) => {
    pick(h, to!);
    return edited(h, bytes, () => h.editor.paste({ text: text! }));
  },
  decimal: ({ target, edits }, _bytes, [ref]) => {
    const at = { ...target, selection: selected(ref!) };
    const r = editorDecimalStep(at, edits.route, EN_US, 1);
    return r.ok
      ? { ops: r.ops.map((op) => ('ref' in op ? op.ref : 'ranges' in op ? op.ranges : op.op)) }
      : { refusal: r.refusal.code };
  },
  entry: ({ target }, _bytes, [ref]) => ({
    refusal: entryRefusal({ ...target, selection: selected(ref!) }),
  }),
  placeIndex: openedAt,
  placeLines: openedAt,
  merge: (h, bytes, [ref]) => {
    pick(h, ref!);
    return edited(h, bytes, () => h.editor.mergeCells({ dropValues: true }));
  },
  structure: (h, bytes, [ref]) => {
    pick(h, ref!);
    return edited(h, bytes, () => h.editor.deleteRows());
  },
  clear: (h, bytes, [ref]) => {
    pick(h, ref!);
    return edited(h, bytes, () => h.editor.clearValues());
  },
  format: (h, bytes, [ref]) => {
    pick(h, ref!);
    return edited(h, bytes, () => h.editor.applyFormat({ bold: true }));
  },
  check: ({ target }, _bytes, [ref]) => {
    const asked: string[] = [];
    const found = shownCheck(target.pkg, target.entry.partName, selected(ref!), (s) => {
      asked.push(refsOf(s));
      return refsOf(s);
    });
    return { found: found ?? null, asked };
  },
  clearState: ({ target }, _bytes, [ref, maxOps]) => {
    const { pkg, entry } = target;
    const r = shownClearRefusals(pkg, entry, selected(ref!), { maxOps: Number(maxOps) });
    const said = [r.clearValuesRefusal, r.clearRefusal].map((x) => x?.detail ?? x?.code ?? null);
    return { values: said[0], formats: said[1] };
  },
  formatState: ({ target }, _bytes, [ref]) => ({
    refusal: shownFormatRefusal(target.pkg, target.entry.partName, selected(ref!))?.code ?? null,
  }),
  shownIn: ({ target }, _bytes, [ref]) => {
    const r = selectionClearOps({ ...target, selection: selected(ref!) }, 'contents');
    return 'refusal' in r
      ? { refusal: r.refusal.code }
      : { refs: r.ops.map((op) => ('ref' in op ? op.ref : op.op)), skipped: r.skipped };
  },
  cellShown: (_h, bytes, [ref]) => {
    const { start } = rangeOf(ref!);
    return { shown: cellShown(unpack(bytes).sheet, start.row, start.col) };
  },
  clearMany: ({ target }, _bytes, [kind, ...refs]) => {
    const r = clearManyOps(target, partsOf(refs), kind === 'formats' ? 'formats' : 'contents');
    return 'refusal' in r
      ? { refusal: r.refusal.code }
      : { ops: r.ops.map((op) => `${op.op} ${'ref' in op ? op.ref : ''}`) };
  },
  clearRanges: ({ target }, _bytes, refs) => {
    const r = clearRangesOps(target, partsOf(refs));
    return 'refusal' in r
      ? { refusal: r.refusal.code }
      : { ops: r.ops.map((op) => `${op.op} ${'ref' in op ? op.ref : ''}`) };
  },
  hiddenValue: (_h, bytes, [ref]) => ({
    at: hiddenValueIn(unpack(bytes).sheet, rangeOf(ref!)) ?? null,
  }),
  shownOf: (_h, bytes, [ref]) => shown(bytes, ref!),
  shownPart: (_h, bytes, [ref]) => shown(bytes, ref!),
  shownRuns: (_h, bytes, [axis, first, last]) => ({
    runs: [
      ...shownRuns(
        unpack(bytes).sheet,
        axis === 'col' ? 'col' : 'row',
        Number(first),
        Number(last)
      ),
    ].map((r) => `${r.first}-${r.last}`),
  }),
  forFormat: ({ target }, _bytes, [ref]) => {
    const r = selectionFormatOps({ ...target, selection: selected(ref!) }, { bold: true });
    return 'refusal' in r
      ? { refusal: r.refusal.code }
      : { refs: r.ops.map((op) => ('ref' in op ? op.ref : op.op)), skipped: r.skipped };
  },
  anyShown: (_h, bytes, [first, last]) => ({
    any: anyShown(unpack(bytes).sheet, 'row', Number(first), Number(last)),
  }),
  arrayMasters: arrayAt,
  arrayCells: arrayAt,
  lockStyles: locksAt,
  lockIndex: locksAt,
  wrapped: (_h, bytes, [ref]) => {
    const { start, end } = rangeOf(ref!);
    const box = [start.row, start.col, end.row, end.col] as const;
    return { at: wrappedValueCell(unpack(bytes).part, box) ?? null };
  },
};

function shown(bytes: Uint8Array, ref: string) {
  const s = shownOf(unpack(bytes).sheet, selected(ref));
  if (s.kind === 'pieces') return { kind: s.kind, refs: refsOf(s.selection) };
  return { kind: s.kind, refusal: s.kind === 'refused' ? s.refusal.code : null };
}

interface Plan {
  readonly layout: Layout;
  readonly args: readonly string[];
  readonly expected: object;
  /** The layout of the control, and the answer that it must give. */
  readonly control: readonly [Layout, object];
}

const wrote = (changed: string) => ({ refusal: null, subject: null, changed });
const refused = (refusal: string, subject: string | null = null) => ({
  refusal,
  subject,
  changed: '',
});
const plan = (
  layout: Layout,
  args: readonly string[],
  expected: object,
  other: Layout,
  answer: object
): Plan => ({ layout, args, expected, control: [other, answer] });

/** A delete of rows 2 to 6 moves row 7 to row 2, so each cell below row 1 changes. */
const BELOW_ROW_1 = ['A', 'B', 'C', 'D']
  .flatMap((col) => [2, 3, 4, 5, 6, 7].map((r) => col + r))
  .join(' ');

/** A paste of shown cells over themselves keeps the outline, and one that changes them ends it. */
const PASTES = [
  plan(ROWS, ['A2:A6', 'C2'], { ...wrote('C2 C6'), waits: true }, NONE, {
    ...wrote('C2 C3 C4 C5 C6'),
    waits: true,
  }),
  plan(ROWS, ['A2:A6', 'A6'], { ...wrote('A6 A7'), waits: false }, NONE, {
    ...wrote('A10 A6 A7 A8 A9'),
    waits: false,
  }),
] as const;

const ARRAYS = [
  plan({ array: 'B2:B3' }, ['3'], { array: 'B2:B3' }, NONE, { array: null }),
  plan({ array: 'B2:B3' }, ['5'], { array: null }, { array: 'B4:B6' }, { array: 'B4:B6' }),
] as const;

/** A piece of a range has no value op when it is locked and empty, and has one when it holds a value. */
const CLEARED = ['clearValues A2', 'clearFormats A2', 'clearFormats A6'];
const CLEARED_ALL = ['clearValues A2', 'clearFormats A2', 'clearValues A6', 'clearFormats A6'];
const GAP: Layout = { locked: true, open: ['A2'], empty: ['A6'] };

const LOCKS = [
  plan(
    { locked: true, open: ['A2'] },
    ['A2', 'A3'],
    { locked: 'A3' },
    { locked: true },
    {
      locked: 'A2 A3',
    }
  ),
  plan(
    { locked: true, open: ['A3'] },
    ['A2', 'A3'],
    { locked: 'A2' },
    { open: ['A3'] },
    {
      locked: null,
    }
  ),
] as const;

/** A sheet opens with a cell that shows as its active cell. */
const OPENS = [
  plan({ ...ROWS, active: 'A3' }, [], { active: 'A6' }, { active: 'A3' }, { active: 'A3' }),
  plan({ ...COLUMN, active: 'B2' }, [], { active: 'C2' }, { active: 'B2' }, { active: 'B2' }),
] as const;

export const PLANS: Readonly<Record<Site, readonly [Plan, Plan]>> = {
  pasteBefore: PASTES,
  pasteAfter: PASTES,
  cellsIn: PASTES,
  place: [
    plan(ROWS, ['A2', '9\r\n8'], wrote('A2 A6'), NONE, wrote('A2 A3')),
    plan(COLUMN, ['A1', '9\t8'], wrote('A1 C1'), NONE, wrote('A1 B1')),
  ],
  decimal: [
    plan(ROWS, ['A3:A5'], { refusal: 'hidden-cells' }, NONE, { ops: ['A3:A5'] }),
    plan(ROWS, ['A2:A6'], { ops: ['A2', 'A6'] }, NONE, { ops: ['A2:A6'] }),
  ],
  entry: [
    plan(ROWS, ['A3'], { refusal: { code: 'hidden-entry', subject: 'A3' } }, NONE, {
      refusal: null,
    }),
    plan(COLUMN, ['B2'], { refusal: { code: 'hidden-entry', subject: 'B2' } }, ROWS, {
      refusal: null,
    }),
  ],
  placeIndex: OPENS,
  placeLines: OPENS,
  merge: [
    plan(ROWS, ['A2:A6'], refused('hidden-merge', 'A3'), NONE, wrote('A3 A4 A5 A6')),
    plan(COLUMN, ['A1:C1'], refused('hidden-merge', 'B1'), NONE, wrote('B1 C1')),
  ],
  structure: [
    plan(
      ROWS,
      ['A6:A7'],
      wrote('A6 A7 B6 B7 C6 C7 D6 D7'),
      { rows: [7] },
      refused('hidden-delete')
    ),
    plan(ROWS, ['A2:A6'], refused('hidden-delete'), { rows: [1] }, wrote(BELOW_ROW_1)),
  ],
  clear: [
    plan(ROWS, ['A2:A6'], wrote('A2 A6'), NONE, wrote('A2 A3 A4 A5 A6')),
    plan(COLUMN, ['A1:C1'], wrote('A1 C1'), NONE, wrote('A1 B1 C1')),
  ],
  format: [
    plan(ROWS, ['A2:A6'], wrote('A2 A6'), NONE, wrote('A2 A3 A4 A5 A6')),
    plan(COLUMN, ['A1:C1'], wrote('A1 C1'), NONE, wrote('A1 B1 C1')),
  ],
  check: [
    plan(ROWS, ['A2:A6'], { found: 'A2 A6', asked: ['A2:A6', 'A2 A6'] }, NONE, {
      found: 'A2:A6',
      asked: ['A2:A6'],
    }),
    plan(ROWS, ['A3:A5'], { found: null, asked: ['A3:A5'] }, NONE, {
      found: 'A3:A5',
      asked: ['A3:A5'],
    }),
  ],
  clearState: [
    plan(
      { count: 70, rows: EVEN },
      ['A1:A70', '34'],
      { values: 'command-too-large', formats: null },
      { count: 70 },
      { values: null, formats: null }
    ),
    plan(
      { count: 70, rows: EVEN, locked: true },
      ['A1:A70', '35'],
      { values: null, formats: 'hidden-ranges' },
      { count: 70, locked: true },
      { values: null, formats: null }
    ),
  ],
  formatState: [
    plan(COLUMN, ['A1:B10000'], { refusal: null }, NONE, { refusal: 'range-too-large' }),
    plan(ROWS, ['A1:B10000'], { refusal: 'range-too-large' }, COLUMN, { refusal: null }),
  ],
  shownIn: [
    plan(ROWS, ['A2:A6'], { refs: ['A2', 'A6'], skipped: true }, NONE, {
      refs: ['A2:A6'],
      skipped: false,
    }),
    plan(ROWS, ['A3:A5'], { refusal: 'hidden-cells' }, NONE, { refs: ['A3:A5'], skipped: false }),
  ],
  cellShown: [
    plan(ROWS, ['A3'], { shown: false }, NONE, { shown: true }),
    plan({ rows: [3], merges: ['A3:A4'] }, ['A3'], { shown: true }, ROWS, {
      shown: false,
    }),
  ],
  clearMany: [
    plan(
      ROWS,
      ['contents', 'A2', 'A6'],
      { ops: ['setCellValue A2', 'setCellValue A6'] },
      { blank: true },
      { ops: [] }
    ),
    plan(
      ROWS,
      ['formats', 'C2:D2'],
      { ops: ['setCellFormatIndex D2'] },
      { blank: true },
      {
        ops: [],
      }
    ),
  ],
  clearRanges: [
    plan(GAP, ['A2', 'A6'], { ops: CLEARED }, { ...GAP, locked: false }, { ops: CLEARED_ALL }),
    plan({ ...GAP, empty: [] }, ['A2', 'A6'], { ops: CLEARED_ALL }, GAP, { ops: CLEARED }),
  ],
  hiddenValue: [
    plan(ROWS, ['A2:A6'], { at: 'A3' }, NONE, { at: null }),
    plan(COLUMN, ['A1:C1'], { at: 'B1' }, NONE, { at: null }),
  ],
  shownOf: [
    plan(ROWS, ['A2:A6'], { kind: 'pieces', refs: 'A2 A6' }, NONE, { kind: 'all', refusal: null }),
    plan(ROWS, ['A3:A5'], { kind: 'refused', refusal: 'hidden-cells' }, NONE, {
      kind: 'all',
      refusal: null,
    }),
  ],
  shownPart: [
    plan(COLUMN, ['A1:C2'], { kind: 'pieces', refs: 'A1:A2 C1:C2' }, NONE, {
      kind: 'all',
      refusal: null,
    }),
    plan(
      { rows: [3], merges: ['A3:A4'] },
      ['A3:A4'],
      { kind: 'pieces', refs: 'A4 A3' },
      { rows: [3] },
      { kind: 'pieces', refs: 'A4' }
    ),
  ],
  shownRuns: [
    plan(ROWS, ['row', '0', '6'], { runs: ['0-1', '5-6'] }, NONE, { runs: ['0-6'] }),
    plan(COLUMN, ['col', '0', '3'], { runs: ['0-0', '2-3'] }, NONE, { runs: ['0-3'] }),
  ],
  forFormat: [
    plan(ROWS, ['A2:A6'], { refs: ['A2', 'A6'], skipped: true }, NONE, {
      refs: ['A2:A6'],
      skipped: false,
    }),
    plan(ROWS, ['A3:A5'], { refusal: 'hidden-cells' }, NONE, { refs: ['A3:A5'], skipped: false }),
  ],
  anyShown: [
    plan(ROWS, ['2', '4'], { any: false }, NONE, { any: true }),
    plan(ROWS, ['2', '5'], { any: true }, { rows: [3, 4, 5, 6] }, { any: false }),
  ],
  arrayMasters: ARRAYS,
  arrayCells: ARRAYS,
  lockStyles: LOCKS,
  lockIndex: LOCKS,
  wrapped: [
    plan({ wrapped: 'B2' }, ['A1:B3'], { at: 'B2' }, NONE, { at: null }),
    plan({ wrapped: 'B2' }, ['C1:D3'], { at: null }, { wrapped: 'C2' }, { at: 'C2' }),
  ],
};

/** What a site gives for `args` on a sheet with `layout`. */
export async function observe(site: Site, layout: Layout, args: readonly string[]) {
  const bytes = book(layout);
  const h = await loaded(bytes);
  try {
    return ACTIONS[site](h, bytes, args);
  } finally {
    h.editor.destroy();
  }
}
