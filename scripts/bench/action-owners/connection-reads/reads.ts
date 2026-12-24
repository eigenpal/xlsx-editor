// Observe the warm consumer separately from constructing its fixture. Trace reads on
// the actual index, including lookups when the owner records zero full builds.
import { Window } from 'happy-dom';
import { EN_US, cellFormat } from '../../../../packages/core/src/cascade/index.ts';
import { sheetIndex, styleLists } from '../../../../packages/core/src/store/index.ts';
import { sheetIndexTestRecorder } from '../../../../packages/core/src/store/workbook/sheet-index.ts';
import {
  CellEditing,
  type EditRoute,
  type EditTarget,
} from '../../../../packages/core/src/editor/cell-editing.ts';
import { cellAnnouncement } from '../../../../packages/core/src/editor/cell-announcement.ts';
import { connectedText } from '../../../../packages/core/src/editor/connected-display.ts';
import {
  connectedValues,
  confirmedInput,
  coversFormulas,
} from '../../../../packages/core/src/editor/connected-values.ts';
import { conditionalFormatAt } from '../../../../packages/core/src/editor/editor-model.ts';
import {
  decimalStepOps,
  decimalStepsDetail,
  numberAt,
  selectionDecimalSteps,
} from '../../../../packages/core/src/editor/decimal-selection.ts';
import { previewNumberFormat } from '../../../../packages/core/src/editor/number-format-entry.ts';
import { selectCell } from '../../../../packages/core/src/editor/selection.ts';
import { connectedStale } from '../../../../packages/core/src/editor/workbook-state.ts';
import type { ConnectionCell } from '../../../../packages/core/src/editor/connection/types.ts';
import type { FormulaResultReader } from '../../../../packages/core/src/layout/formula-result.ts';
import { countProperty, countLookups, type Probe } from './case.ts';
import { A1, B1, CURRENT, RANGE, book, loaded } from './fixture.ts';

const CELL_SITES = [
  'announce',
  'begin',
  'text',
  'input',
  'proof',
  'step',
  'number',
  'selection',
  'conditional',
  'preview',
  'styles',
  'stale',
] as const;
type CellSite = (typeof CELL_SITES)[number];
type Subject = Awaited<ReturnType<typeof loaded>>;

function route(waiting: boolean, onRead: (row: number, col: number) => void): EditRoute {
  const view = {
    sheet: 'Items',
    range: RANGE,
    revision: 1,
    runId: 1,
    state: 'current' as const,
    current: true,
    complete: true,
    unresolved: false,
    cell(sheet: string, row: number, col: number) {
      onRead(row, col);
      return sheet === 'Items' && row === 0 && col === 0 ? CURRENT : undefined;
    },
  };
  const refuse = () => {
    throw new Error('unexpected-write');
  };
  return {
    waiting: () => waiting,
    useStoredValues: () => false,
    results: () => view,
    workbookClosed: () => {},
    savesInHost: () => true,
    edit: refuse,
    step: refuse,
  };
}

// A detached cell editor isolates begin from the reads of the full editor snapshot.
function begin(target: EditTarget, stage: HTMLElement) {
  let publishes = 0;
  const unexpected = () => {
    throw new Error('unexpected-command');
  };
  const edits = new CellEditing({
    target: () => target,
    viewing: () => false,
    loading: () => false,
    locale: () => EN_US,
    t: (key) => key,
    surface: () => null,
    say: () => {},
    holds: () => true,
    silence: () => {},
    merges: () => [],
    cellFont: unexpected,
    publish: () => {
      publishes++;
    },
    publishDraft: unexpected,
    schedule: () => {},
    render: () => {},
    showSheet: unexpected,
    reveal: () => {},
    moveFrom: unexpected,
    restore: unexpected,
  });
  edits.attach(stage);
  try {
    const result = edits.begin(undefined, 'edit', false);
    return { ok: result.ok, draft: edits.draft, changed: edits.changed, publishes };
  } finally {
    edits.reset();
    edits.detach();
  }
}

function call(
  site: CellSite,
  alternate: boolean,
  h: Subject,
  read: FormulaResultReader,
  stage: HTMLElement
) {
  const { target, part, editor, edits } = h;
  const { pkg, index, entry } = target;
  const { partName } = entry;
  const selection = selectCell(0, A1, []);
  switch (site) {
    case 'announce':
      return cellAnnouncement(
        pkg,
        index,
        partName,
        A1,
        EN_US,
        (key, p) =>
          [key, p?.ref, p?.content, p?.formula, p?.text].filter((x) => x !== undefined).join('|'),
        true,
        undefined,
        read
      );
    case 'begin':
      return begin({ ...target, selection: selectCell(0, alternate ? B1 : A1, []) }, stage);
    case 'text':
      // A confirmed result of A1, or the stored number of B1.
      return connectedText(
        target,
        alternate ? { ...B1, text: '3', state: 'stored' } : CURRENT,
        EN_US
      );
    case 'input':
      return confirmedInput(part, 0, alternate ? 0 : 1);
    case 'proof': {
      const cell: ConnectionCell = alternate ? { ...CURRENT, col: 1 } : CURRENT;
      return coversFormulas(part, new Map([['0:' + cell.col, cell]]));
    }
    case 'step':
      return decimalStepOps(pkg, index, entry, selection, EN_US, -1, undefined, read);
    case 'number':
      return numberAt(pkg, index, partName, A1, read);
    case 'selection': {
      const steps = selectionDecimalSteps(pkg, index, partName, selection, EN_US, undefined, read);
      return { steps, detail: decimalStepsDetail(steps) };
    }
    case 'conditional': {
      const rule = conditionalFormatAt(
        pkg,
        index,
        partName,
        A1,
        cellFormat(pkg, index, undefined).format,
        EN_US,
        read
      );
      return rule ? { bold: rule.bold, italic: rule.italic } : null;
    }
    case 'preview':
    case 'styles':
      return previewNumberFormat(editor, '0.00');
    case 'stale':
      return connectedStale(edits, pkg, entry);
  }
}

function measure(
  site: CellSite,
  alternate: boolean,
  h: Subject,
  stage: HTMLElement,
  fault = false
) {
  const { pkg, index, entry } = h.target;
  const recorder = sheetIndexTestRecorder();
  const sheet = sheetIndex(h.part);
  const styles = styleLists(pkg, index);
  const reads: string[] = [];
  const old = h.edits.route;
  const proof = site === 'proof' || site === 'stale';
  const field = proof ? 'formulas' : 'cells';
  let hits = 0,
    formats = 0;
  const keys: number[] = [],
    formatsRead: number[] = [];
  const restoreCells = countLookups(sheet.cells, keys);
  const restoreFormats = countLookups(styles.numFmts, formatsRead);
  const restore = countProperty(sheet, field, () => {
    hits++;
  });
  const restoreStyles = countProperty(styles, 'numFmts', () => {
    formats++;
  });
  const waiting = site === 'stale' || alternate;
  h.edits.route = route(waiting, (r, c) => reads.push(r + ':' + c));
  recorder.reset();
  try {
    const read = connectedValues(h.edits.route, h.target, entry);
    if (!read) throw new Error('missing-reader');
    if (fault) {
      if (site === 'styles') styleLists(pkg, index).numFmts.get(2);
      else if (proof) void sheetIndex(h.part).formulas;
      else sheetIndex(h.part).cells.get(0);
    }
    const result = call(site, alternate, h, read, stage);
    return {
      result,
      hits,
      formats,
      reads,
      keys,
      formatsRead,
      builds: recorder.builds,
      cells: recorder.cells,
    };
  } finally {
    h.edits.route = old;
    restoreStyles();
    restore();
    restoreFormats();
    restoreCells();
    recorder.reset();
  }
}

const REFUSED = {
  code: 'decimals-unchanged',
  detail: 'noPlaces',
  reason: { key: 'disabledReason.decimalsNoShownPlaces' },
};
const OP = {
  op: 'applyFormat',
  sheet: 'Items',
  ref: 'A1',
  patch: { numberFormat: { code: '0.0' } },
};
const BASE = 'grid.activeFormula|A1|12.25|=B1*2';
const WITHHELD = 'grid.staleResult|grid.activeFormulaNoResult|A1||=B1*2';

function expectation(site: CellSite, alternate: boolean, fault = false) {
  const values: Record<CellSite, unknown> = {
    announce: alternate ? WITHHELD : BASE,
    begin: { ok: true, draft: alternate ? '3' : '=B1*2', changed: false, publishes: 1 },
    text: alternate ? '3' : '12.25',
    input: !alternate,
    proof: !alternate,
    step: alternate ? { ok: false, refusal: REFUSED } : { ok: true, ops: [OP] },
    number: alternate ? null : 12.25,
    selection: {
      steps: { increase: null, decrease: alternate ? REFUSED : null },
      detail: { shownText: null, activeWritten: true, activeNumber: alternate ? null : 12.25 },
    },
    conditional: alternate ? null : { bold: true, italic: false },
    preview: alternate
      ? { ok: true, text: '-1234.57', sample: true, stale: true }
      : { ok: true, text: '12.25', sample: false },
    styles: alternate
      ? { ok: true, text: '-1234.57', sample: true, stale: true }
      : { ok: true, text: '12.25', sample: false },
    stale: alternate ? null : { stale: true },
  };
  const preview = site === 'preview' || site === 'styles';
  const count =
    site === 'proof' || site === 'selection' || site === 'announce' || site === 'begin' || preview
      ? 2
      : 1;
  const usesView = [
    'announce',
    'conditional',
    'preview',
    'styles',
    'step',
    'number',
    'selection',
  ].includes(site);
  return {
    result: values[site],
    hits: count + Number(fault && site !== 'styles'),
    formats: Number(preview) + Number(fault && site === 'styles'),
    reads: !alternate && usesView ? (site === 'selection' ? ['0:0', '0:0'] : ['0:0']) : [],
    keys: [
      ...(fault && !['styles', 'stale', 'proof'].includes(site) ? [0] : []),
      ...(site === 'stale'
        ? []
        : site === 'proof' || site === 'text'
          ? [Number(alternate)]
          : site === 'input'
            ? [Number(!alternate)]
            : site === 'begin'
              ? [Number(alternate), Number(alternate)]
              : count === 2
                ? [0, 0]
                : [0]),
    ],
    formatsRead: preview ? [...(fault && site === 'styles' ? [2] : []), 2, 2] : [],
    builds: 0,
    cells: 0,
  };
}

export async function readCases(): Promise<Probe[]> {
  const win = new Window();
  const stage = (win.document as unknown as Document).createElement('div');
  const bytes = [book(), book('literal')];
  const handles: Subject[] = [];
  const cases: Probe[] = [];
  try {
    for (const input of bytes) handles.push(await loaded(input));
    for (const site of CELL_SITES) {
      const which = (alternate: boolean) => (site === 'stale' && alternate ? 1 : 0);
      const run = (alternate: boolean, fault = false) =>
        measure(site, alternate, handles[which(alternate)]!, stage, fault);
      for (const alt of [false, true]) {
        const expected = expectation(site, alt);
        const variant = alt ? 'alternate' : 'first';
        const controls = [
          { name: 'extra-read', expected: expectation(site, alt, true), actual: run(alt, true) },
          { name: 'wrong-input', expected: expectation(site, !alt), actual: run(!alt) },
        ];
        cases.push({
          site,
          state: 'active',
          variant,
          books: [bytes[which(alt)]!],
          args: {
            variant,
            site,
            point:
              (['begin', 'proof', 'text'].includes(site) && alt) || (site === 'input' && !alt)
                ? B1
                : A1,
            waiting: site === 'stale' || alt,
            range: RANGE,
            current: CURRENT,
            code: site === 'preview' || site === 'styles' ? '0.00' : null,
            step: site === 'step' ? -1 : null,
          },
          expected,
          actual: run(alt),
          controls,
        });
      }
    }
    return cases;
  } finally {
    for (const h of handles) h.editor.destroy();
    await win.happyDOM.close();
  }
}
