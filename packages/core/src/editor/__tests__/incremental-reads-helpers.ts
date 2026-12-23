// The seeded comparison of clean and incremental reads (change `workbook-action-performance`,
// task 2.4). Two stores open the same bytes and take the same seeded actions. After each action,
// store A reads its warm revision first and the saved bytes read again second; store B reads in
// the other order. The four answers must be equal, and the two warm reads must do the same
// derivations and full builds, so a clean read never feeds an incremental one. The answers
// cover problem order, cell membership, value types, the stale state, the sheet facts, hidden
// lines, the row and column geometry, the window layout and the history.
//
// The workbook has `x:row/@hidden` and `@ht` rows (`CT_Row`, ECMA-376 Part 1, 18.3.1.73), a
// hidden and a narrow column (`x:col`, 18.3.1.13), wrapped text (`x:alignment/@wrapText`,
// `CT_CellAlignment`, 18.8.1), a cell format with a larger font (`x:font`, 18.8.22), a merged
// range (`x:mergeCell`, 18.3.1.54), a conditional formatting rule (`x:conditionalFormatting`,
// 18.3.1.18) on a sheet of its own, shared and array formulas (`x:f`, 18.3.1.40), shared strings (`x:si`, 18.4.8) and a
// drawing anchored to rows (`xdr:twoCellAnchor`, 20.5.2.33).

import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { readXlsx, xmlPartOf, type XlsxPackage } from '../../store/package/package.ts';
import { saveXlsx } from '../../store/package-write/save.ts';
import { attr, child, textOf } from '../../store/package/query.ts';
import { sharedStringItems, workbookIndex } from '../../store/workbook/workbook-index.ts';
import { sheetIndex, sheetIndexTestRecorder } from '../../store/workbook/sheet-index.ts';
import { WorkbookDocumentStore, type TransactResult } from '../../store/store/document-store.ts';
import type { WorkbookOp } from '../../store/store/ops.ts';
import { workProbeTestRecorder } from '../../store/work-probe.ts';
import { cellValue, sheetStale } from '../../cascade/values.ts';
import { hiddenLines, sheetFacts, type ValuedLine } from '../sheet-facts.ts';
import type { AxisIndex } from '../../layout/axis.ts';
import { PRINT_PROFILE, zoomProfile, type GridProfile } from '../../layout/metrics.ts';
import { rowAxisTestRecorder } from '../../layout/row-axis-delta.ts';
import { rowHeightTestRecorder } from '../../layout/row-height.ts';
import { layoutSheet } from '../../layout/sheet-layout.ts';
import type { TextMeasurer } from '../../layout/text/measurer.ts';

export const ROWS = 48;
/** The rows and columns that each read covers: past the last row, the hidden column and more. */
const SPAN = ROWS + 12;
const COLS = 12;
/** Exact profiles: a pixel is a binary fraction of a point, so the row axis can derive. */
const PROFILES: readonly GridProfile[] = [PRINT_PROFILE, zoomProfile(1)];
const VIEWS = [
  { width: 500, height: 600, scrollX: 0, scrollY: 0 },
  { width: 500, height: 300, scrollX: 0, scrollY: 450 },
];
const LONG = 'word '.repeat(24);
const WRAP =
  '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1">' +
  '<alignment wrapText="1"/></xf>';
const LARGE_FONT =
  '<font><sz val="24"/><color theme="1"/><name val="Carlito"/><family val="2"/>' +
  '<scheme val="minor"/></font>';
const LARGE = '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>';
const PNG = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);
const ANCHOR =
  '<xdr:twoCellAnchor><xdr:from><xdr:col>5</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>30' +
  '</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>7</xdr:col><xdr:colOff>0' +
  '</xdr:colOff><xdr:row>34</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:pic><xdr:nvPicPr>' +
  '<xdr:cNvPr id="2" name="Picture 2"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill>' +
  '<a:blip r:embed="rIdImg1"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr>' +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/>' +
  '</xdr:twoCellAnchor>';
const RULE =
  '<conditionalFormatting sqref="A1:A40"><cfRule type="cellIs" dxfId="0" priority="1" ' +
  'operator="greaterThan"><formula>20</formula></cfRule></conditionalFormatting>';

/** The shared strings of the workbook that each sequence opens. */
const FILE_STRINGS = ['red', 'green', 'blue'];

/** The bytes of the workbook. Each store reads them on its own, so no two share an object. */
export function workbookBytes(): Uint8Array {
  const rows: string[] = [];
  for (let n = 1; n <= ROWS; n += 1) {
    if (n % 9 === 0) continue;
    const cells = [c(`A${n}`, n), c(`B${n}`, n % 3, { t: 's' })];
    if (n % 5 === 0) cells.push(c(`C${n}`, `${LONG}${n}`, { s: 1 }));
    if (n === 4) cells.push('<c r="D4"><f t="shared" ref="D4:D6" si="0">A4*2</f><v>8</v></c>');
    if (n === 5 || n === 6) cells.push(`<c r="D${n}"><f t="shared" si="0"/><v>${n * 2}</v></c>`);
    if (n === 12) cells.push('<c r="E12"><f t="array" ref="E12:E13">A12:A13</f><v>12</v></c>');
    if (n === 13) cells.push('<c r="E13"><v>13</v></c>');
    if (n === 16) cells.push(c('G16', 'big', { s: 2 }));
    const attrs = n === 3 ? 'ht="28" customHeight="1"' : n === 7 || n === 8 ? 'hidden="1"' : '';
    rows.push(row(n, cells, attrs));
  }
  return buildXlsx({
    sheets: [
      {
        name: 'S',
        rows: rows.join(''),
        cols:
          '<cols><col min="3" max="3" width="9" customWidth="1"/>' +
          '<col min="8" max="8" width="6" hidden="1" customWidth="1"/></cols>',
        merges: ['C20:D22'],
        drawing: {
          anchors: ANCHOR,
          images: [{ relId: 'rIdImg1', name: 'image1.png', bytes: PNG, contentType: 'image/png' }],
        },
      },
      {
        name: 'T',
        rows:
          row(1, [c('A1', 1, { f: 'S!A1+1' }), c('B1', 0, { t: 's' })]) +
          row(3, [c('A3', true)], 'hidden="1"'),
      },
      {
        // The rule refuses a structural edit of its sheet, so it has a sheet of its own.
        name: 'R',
        rows: row(1, [c('A1', 30), c('B1', 2, { t: 's' })]) + row(2, [c('A2', 10)]),
        afterMerges: RULE,
      },
    ],
    strings: FILE_STRINGS,
    styles: {
      fonts: [LARGE_FONT],
      cellXfs: [WRAP, LARGE],
      dxfs: ['<dxf><font><b/></font></dxf>'],
    },
  });
}

export function readPackage(bytes: Uint8Array): XlsxPackage {
  const read = readXlsx(bytes);
  if (!read.ok) throw new Error('the workbook did not read');
  return read.pkg;
}

/** The saved bytes of `pkg`, read again: no cache holds any of its objects. */
export const reopened = (pkg: XlsxPackage): XlsxPackage => readPackage(saveXlsx(pkg));

function line(l: ValuedLine): unknown[] {
  const out: unknown[] = [l.size];
  for (let v = -1; v <= SPAN; v += 1) out.push(l.has(v), l.prev(v) ?? null, l.next(v) ?? null);
  return out;
}

function axis(a: AxisIndex, count: number): unknown {
  const out: number[] = [a.total, a.indexAt(1e9), a.offsetOf(1_048_575)];
  for (let i = 0; i <= count; i += 1) {
    const at = a.offsetOf(i);
    out.push(a.sizeOf(i), at, a.indexAt(at), a.indexAt(at + 0.5), a.indexAt(at - 0.5));
  }
  return out;
}

/**
 * The answers of one revision. `content` excludes the stale state, the window layout that shows
 * it, and the shared string items: an undo keeps the stale state and the appended items by design
 * (`document-store.ts`), so the history compares `content` alone. `strings` holds the items of
 * the file and the items that a cell names, each at its index. An appended item that no cell
 * names is null, and is absent at the end: a save leaves its text out (`applySaveRules`).
 */
export interface Reads {
  readonly content: string;
  readonly stale: string;
  readonly panes: string;
  readonly strings: string;
}

export function reads(pkg: XlsxPackage, measurer: TextMeasurer): Reads {
  const index = workbookIndex(pkg);
  if (!index) throw new Error('no workbook index');
  const content: unknown[] = [];
  const stale: unknown[] = [index.fullCalcOnLoad];
  const panes: unknown[] = [];
  const named = new Set<number>();
  for (const entry of index.sheets) {
    const part = xmlPartOf(pkg, entry.partName);
    if (!part) throw new Error(`no part ${entry.partName}`);
    const sheet = sheetIndex(part);
    const isStale = sheetStale(index, part.root);
    stale.push(entry.name, isStale);
    const cells: unknown[] = [];
    for (const key of sheet.order) {
      const e = sheet.cells.get(key)!;
      const shown = cellValue(pkg, index, e.el, false);
      if (attr(e.el, 't') === 's') named.add(Number(textOf(child(e.el, 'x:v'))));
      stale.push(cellValue(pkg, index, e.el, isStale));
      cells.push([
        key,
        e.row,
        e.col,
        attr(e.el, 'r') ?? null,
        attr(e.el, 's') ?? null,
        textOf(child(e.el, 'x:f')),
        attr(child(e.el, 'x:f'), 'ref') ?? null,
        shown,
      ]);
    }
    const facts = sheetFacts(sheet);
    const hidden = hiddenLines(sheet);
    const lines: unknown[] = [facts.lastRow, facts.lastCol];
    for (let i = -1; i <= SPAN; i += 1) lines.push(hidden.row(i), line(facts.column(i % COLS)));
    for (let i = -1; i <= COLS; i += 1) lines.push(hidden.col(i), line(facts.row(i)));
    const layouts: unknown[] = [];
    for (const profile of PROFILES) {
      for (const [v, view] of VIEWS.entries()) {
        // The window layout of the second view in the print profile only: the geometry of each
        // profile already holds the rows that the other windows show.
        if (v > 0 && profile !== PRINT_PROFILE) continue;
        const out = layoutSheet(pkg, entry.name, view, { measurer, profile });
        if (!out) throw new Error(`no layout of ${entry.name}`);
        layouts.push(
          axis(out.geometry.rows, SPAN),
          axis(out.geometry.columns, COLS),
          out.problems,
          out.conditionalCut
        );
        if (profile === PRINT_PROFILE) panes.push(out.panes, out.frozenEdges);
      }
    }
    content.push(entry.name, sheet.problems, [...sheet.rows.keys()], sheet.formulas, cells);
    content.push(lines, layouts);
  }
  const items = sharedStringItems(pkg, index).map((si, i) =>
    i < FILE_STRINGS.length || named.has(i) ? textOf(child(si, 'x:t')) : null
  );
  while (items.at(-1) === null) items.pop();
  return {
    content: JSON.stringify(content),
    stale: JSON.stringify(stale),
    panes: JSON.stringify(panes),
    strings: JSON.stringify(items),
  };
}

const probe = workProbeTestRecorder();
const axes = rowAxisTestRecorder();
const builds = sheetIndexTestRecorder();
const heights = rowHeightTestRecorder();

/** The derivations and the full builds of `run`, with their reasons. */
export function workOf<T>(run: () => T): { value: T; work: string } {
  probe.reset();
  axes.reset();
  builds.reset();
  heights.reset();
  const value = run();
  const w = probe.snapshot();
  const work = {
    sheetIndexBuilds: builds.builds,
    sheetIndexFallbacks: builds.fallbacks,
    sheetIndexDeltas: w.sheetIndexDeltas,
    sheetIndexReuses: w.sheetIndexReuses,
    rowAxisBuilds: w.rowAxisBuilds,
    rowAxisDeltas: w.rowAxisDeltas,
    rowAxisFallbacks: w.rowAxisFallbacks,
    rowAxisReasons: Object.fromEntries([...axes.rebuilds].sort()),
    rowsRead: heights.measured + heights.cached,
  };
  return { value, work: JSON.stringify(work) };
}

/** A seeded generator (mulberry32): the same seed gives the same sequence on every machine. */
export function random(seed: number): () => number {
  let a = seed >>> 0;
  return () => {
    a = (a + 0x6d2b79f5) >>> 0;
    let t = a;
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

export type Action =
  | { readonly kind: 'ops'; readonly ops: readonly WorkbookOp[] }
  | { readonly kind: 'undo' }
  | { readonly kind: 'redo' };

/**
 * One seeded action. `forced` gives a transaction that must be refused (its first op is valid
 * and its second is not, so it also proves that a refusal is atomic) or a structural op.
 */
export function action(next: () => number, forced?: 'refusal' | 'structure'): Action {
  const pick = (n: number) => Math.floor(next() * n);
  const sheet = ['T', 'R', 'S', 'S', 'S', 'S'][pick(6)]!;
  const r = pick(ROWS + 4) + 1;
  const col = 'ABCDEFGH'[pick(8)]!;
  const ref = `${col}${r}`;
  const box = `${ref}:${'ABCDEFGH'[Math.min(7, 'ABCDEFGH'.indexOf(col) + pick(3))]}${r + pick(3)}`;
  const value = (v: WorkbookOp & { op: 'setCellValue' }): WorkbookOp => v;
  const set = (v: Parameters<typeof value>[0]['value'], at = ref) =>
    value({ op: 'setCellValue', sheet, ref: at, value: v });
  const structure = (): WorkbookOp => {
    const count = pick(2) + 1;
    return pick(2) === 0
      ? { op: 'insertRows', sheet, start: r, count }
      : { op: 'deleteRows', sheet, start: r, count };
  };
  if (forced === 'refusal')
    return {
      kind: 'ops',
      ops: [
        set({ type: 'number', value: 99 }),
        { op: 'setRowHeight', sheet, first: r, last: r, height: 500 },
      ],
    };
  if (forced === 'structure') return { kind: 'ops', ops: [structure()] };
  switch (pick(17)) {
    case 0:
      return { kind: 'ops', ops: [set({ type: 'number', value: pick(100) })] };
    case 1:
      return {
        kind: 'ops',
        ops: [set({ type: 'string', value: ['red', 'blue', 'gold', `new ${pick(9)}`][pick(4)]! })],
      };
    case 2:
      // Long text: a wrapped cell grows its row, an unwrapped one overflows.
      return { kind: 'ops', ops: [set({ type: 'string', value: `${LONG}${pick(9)}` })] };
    case 3:
      return { kind: 'ops', ops: [set({ type: 'formula', text: `A${r}+${pick(5)}` })] };
    case 4:
      return { kind: 'ops', ops: [set({ type: 'boolean', value: pick(2) === 0 })] };
    case 5:
      return { kind: 'ops', ops: [{ op: 'clearValues', sheet, ref: box }] };
    case 6:
      return {
        kind: 'ops',
        ops: [
          {
            op: 'applyFormat',
            sheet,
            ref: box,
            patch: pick(2) ? { bold: true } : { fontSize: 20 },
          },
        ],
      };
    case 7:
      return { kind: 'ops', ops: [{ op: 'setCellFormatIndex', sheet, ref, index: pick(3) }] };
    case 8:
      return {
        kind: 'ops',
        ops: [
          {
            op: 'setColumnWidth',
            sheet,
            first: pick(4) + 1,
            last: pick(4) + 4,
            width: 4 + pick(20),
          },
        ],
      };
    case 9:
      return {
        kind: 'ops',
        ops: [{ op: 'setRowHeight', sheet, first: r, last: r + pick(2), height: pick(3) * 14 }],
      };
    case 10:
      return pick(2) === 0
        ? { kind: 'ops', ops: [{ op: 'mergeCells', sheet, ref: `F${r}:G${r + 1}` }] }
        : { kind: 'ops', ops: [{ op: 'unmergeCells', sheet, ref: 'C20:D22' }] };
    case 11:
      return { kind: 'ops', ops: [structure()] };
    case 12:
      // Two cells of two rows in one transaction.
      return {
        kind: 'ops',
        ops: [
          set({ type: 'number', value: pick(50) }),
          set({ type: 'string', value: 'blue' }, `B${r + 2}`),
        ],
      };
    case 13:
    case 14:
      return { kind: 'undo' };
    default:
      return { kind: 'redo' };
  }
}

/** The outcome of a transaction, without the objects of the new revision. */
export const outcomeOf = (r: TransactResult): string =>
  r.ok ? 'ok' : JSON.stringify({ code: r.rejection.code });

export interface RunTotals {
  steps: number;
  accepted: number;
  refused: number;
  /** Undo and redo attempts, and those that moved a step; the others found an empty stack. */
  undos: number;
  redos: number;
  undone: number;
  redone: number;
  /** Accepted transactions that changed nothing. */
  unchanged: number;
  /** Accepted transactions with a structural op. */
  structural: number;
  /** Steps whose action derived the sheet index, and whose warm read derived the row axis. */
  indexDeltas: number;
  axisDeltas: number;
  /** The refused transactions by code, and the full builds of the row axis by reason. */
  refusals: Record<string, number>;
  axisRebuilds: Record<string, number>;
}

/**
 * Runs one seeded sequence of `length` actions on two stores, with one forced refusal and one
 * forced structural op, and checks every read. Throws with the seed and the step on a mismatch.
 */
export function runSequence(
  seed: number,
  length: number,
  measurer: TextMeasurer,
  totals: RunTotals,
  expectEqual: (actual: unknown, expected: unknown) => void
): void {
  const next = random(seed);
  const bytes = workbookBytes();
  const a = new WorkbookDocumentStore(readPackage(bytes));
  const b = new WorkbookDocumentStore(readPackage(bytes));
  const refusalAt = Math.floor(next() * length);
  const structureAt = (refusalAt + 1 + Math.floor(next() * (length - 1))) % length;
  // The answers before each accepted action (undo) and after each undone one (redo).
  const done: Reads[] = [];
  const undone: Reads[] = [];
  let current = reads(a.package, measurer);
  // The saved bytes of the current revision, read again: a transaction on a store that opens
  // them has no history and no derived index, so it checks the outcome of each transaction.
  let clean = reopened(a.package);
  expectEqual(reads(b.package, measurer), current);
  for (let step = 0; step < length; step += 1) {
    const forced = step === refusalAt ? 'refusal' : step === structureAt ? 'structure' : undefined;
    const act = action(next, forced);
    const where = { seed, step, act };
    const beforeA = a.package;
    const beforeB = b.package;
    const apply = (store: WorkbookDocumentStore): TransactResult =>
      act.kind === 'ops'
        ? store.transact(act.ops)
        : act.kind === 'undo'
          ? store.undo()
          : store.redo();
    if (act.kind === 'undo') totals.undos += 1;
    if (act.kind === 'redo') totals.redos += 1;
    // Order A: the action, the warm revision, then its saved bytes read again.
    const doneA = workOf(() => apply(a));
    const warmA = workOf(() => reads(a.package, measurer));
    const cleanPkg = reopened(a.package);
    const cleanA = reads(cleanPkg, measurer);
    // Order B: the action, the saved bytes read again, then the warm revision.
    const doneB = workOf(() => apply(b));
    const cleanB = reads(reopened(b.package), measurer);
    const warmB = workOf(() => reads(b.package, measurer));
    const ra = doneA.value;
    expectEqual({ where, outcome: outcomeOf(doneB.value) }, { where, outcome: outcomeOf(ra) });
    if (forced === 'refusal') expectEqual({ where, ok: ra.ok }, { where, ok: false });
    expectEqual({ where, reads: warmA.value }, { where, reads: cleanA });
    expectEqual({ where, reads: cleanB }, { where, reads: cleanA });
    expectEqual({ where, reads: warmB.value }, { where, reads: cleanA });
    // The clean read before it does not change what the warm read derives or builds, and the
    // two actions do the same work.
    expectEqual({ where, work: doneB.work }, { where, work: doneA.work });
    expectEqual({ where, work: warmB.work }, { where, work: warmA.work });
    const derived = JSON.parse(doneA.work) as { sheetIndexDeltas: number };
    const laid = JSON.parse(warmA.work) as { rowAxisDeltas: number };
    if (derived.sheetIndexDeltas > 0) totals.indexDeltas += 1;
    if (laid.rowAxisDeltas > 0) totals.axisDeltas += 1;
    const reasons = (JSON.parse(warmA.work) as { rowAxisReasons: Record<string, number> })
      .rowAxisReasons;
    for (const [reason, n] of Object.entries(reasons))
      totals.axisRebuilds[reason] = (totals.axisRebuilds[reason] ?? 0) + n;
    // The history: an undo gives the answers before the action that it undoes, a redo the
    // answers after it, and a refusal or an empty stack changes nothing.
    const now = warmA.value;
    // An accepted transaction that changes nothing keeps the revision and adds no undo step.
    const unchanged = a.package === beforeA;
    expectEqual({ where, unchanged: b.package === beforeB }, { where, unchanged });
    if (ra.ok && act.kind === 'ops' && !unchanged) {
      totals.accepted += 1;
      if (act.ops.some((op) => op.op === 'insertRows' || op.op === 'deleteRows'))
        totals.structural += 1;
      done.push(current);
      undone.length = 0;
    } else if (ra.ok && act.kind === 'ops') {
      totals.unchanged += 1;
      expectEqual({ where, reads: now }, { where, reads: current });
    } else if (ra.ok && act.kind === 'undo') {
      totals.undone += 1;
      const want = done.pop()!;
      expectEqual({ where, content: now.content }, { where, content: want.content });
      undone.push(current);
    } else if (ra.ok && act.kind === 'redo') {
      totals.redone += 1;
      const want = undone.pop()!;
      expectEqual({ where, content: now.content }, { where, content: want.content });
      done.push(current);
    } else {
      if (act.kind === 'ops') {
        totals.refused += 1;
        const code = outcomeOf(ra);
        totals.refusals[code] = (totals.refusals[code] ?? 0) + 1;
      }
      expectEqual({ where, same: a.package === beforeA }, { where, same: true });
      expectEqual({ where, reads: now }, { where, reads: current });
    }
    expectEqual(
      { where, history: [b.canUndo, b.canRedo, b.labelForUndo(), b.labelForRedo()] },
      { where, history: [a.canUndo, a.canRedo, a.labelForUndo(), a.labelForRedo()] }
    );
    expectEqual(
      { where, depth: [a.canUndo, a.canRedo] },
      { where, depth: [done.length > 0, undone.length > 0] }
    );
    if (act.kind === 'ops') {
      const cold = new WorkbookDocumentStore(clean);
      const r = cold.transact(act.ops);
      expectEqual({ where, outcome: outcomeOf(r) }, { where, outcome: outcomeOf(ra) });
      const coldReads = reads(cold.package, measurer);
      expectEqual({ where, content: coldReads.content }, { where, content: now.content });
      expectEqual({ where, panes: coldReads.panes }, { where, panes: now.panes });
    }
    clean = cleanPkg;
    current = now;
    totals.steps += 1;
  }
}
