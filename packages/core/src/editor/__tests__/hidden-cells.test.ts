// The commands of the grid on a selection with hidden rows or columns (`shown-cells.ts`), in a
// happy-dom window of its own. A filtered list and a sheet with rows and a column that a user hid
// are saved and opened again, and each hidden cell must hold what it held: `x:row/@hidden` and
// `x:col/@hidden` (ECMA-376 Part 1, 18.3.1.73 and 18.3.1.13) with `x:autoFilter` (18.3.1.2).

import { afterEach, describe, expect, test } from 'bun:test';
import { buildXlsx, c, row, type FixtureSheet } from '../../../../../scripts/fixtures/builder.ts';
import {
  connectEditor,
  refusalText,
  runToolbarCommand,
  toolbarCommandState,
  type ClientMessage,
  type XlsxEditorInstance,
} from '../index.ts';
import {
  WorkbookDocumentStore,
  attr,
  cellKey,
  child,
  formatCellRef,
  parseCellRef,
  readXlsx,
  sheetIndex,
  workbookIndex,
  xmlPartOf,
  type XlsxPackage,
} from '../../store/index.ts';
import { opened, ManualScheduler } from '../connection/__tests__/harness.ts';
import { shownRuns } from '../shown-cells.ts';
import { flushEditor } from './flush-editor.ts';
import { mountConnected } from './connected-mount.ts';
import en from '../../../../i18n/en.json';

let viewers: XlsxEditorInstance[] = [];
afterEach(() => {
  for (const v of viewers) v.destroy();
  viewers = [];
});

const HIDDEN = 'hidden="1"';
const STYLES = {
  cellXfs: [
    '<xf numFmtId="2" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>',
    '<xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>',
  ],
};

/** A plant list that a filter on column B reduces to the ferns: rows 2, 6, 7, and 10 show. */
const FILTERED: FixtureSheet = {
  name: 'Plants',
  rows:
    row(1, [c('A1', 'Bed'), c('B1', 'Kind'), c('C1', 'Pots'), c('D1', 'Twice')]) +
    [2, 3, 4, 5, 6, 7, 8, 9, 10]
      .map((r) => {
        const fern = [2, 6, 7, 10].includes(r);
        return row(
          r,
          [
            c(`A${r}`, `bed ${r}`),
            c(`B${r}`, fern ? 'fern' : 'moss'),
            c(`C${r}`, r * 10, { s: 1 }),
            c(`D${r}`, r * 20, { f: `C${r}*2` }),
          ],
          fern ? '' : HIDDEN
        );
      })
      .join('') +
    row(12, [c('A12', 'below')]),
  beforeMerges:
    '<autoFilter ref="A1:D10"><filterColumn colId="1"><filters><filter val="fern"/></filters></filterColumn></autoFilter>',
};

/** Rows 3 and 4 and column B hidden by hand, and a merged range whose first row is hidden. */
const MANUAL: FixtureSheet = {
  name: 'Beds',
  cols: `<cols><col min="2" max="2" width="9" ${HIDDEN} customWidth="1"/></cols>`,
  rows:
    [1, 2, 3, 4, 5]
      .map((r) =>
        row(
          r,
          ['A', 'B', 'C'].map((col, i) => c(`${col}${r}`, r * 10 + i, { s: 2 })),
          r === 3 || r === 4 ? HIDDEN : ''
        )
      )
      .join('') +
    row(8, [c('E8', 'merged')], HIDDEN) +
    row(9, []),
  merges: ['E8:E9'],
};

const mount = async (sheet: FixtureSheet) => {
  const m = await mountConnected(viewers, buildXlsx({ sheets: [sheet], styles: STYLES }));
  const live = () =>
    m.scroller.ownerDocument.querySelector('[aria-live]')?.textContent?.trim() ?? '';
  return { ...m, live };
};

const at = (ref: string) => {
  const { row: r, col } = parseCellRef(ref)!;
  return { row: r, col };
};
const pick = (v: XlsxEditorInstance, from: string, to = from) => v.select(at(from), at(to));

/** Each stored cell of the first sheet as `ref`: its value, formula, and format index. */
function cellsOf(pkg: XlsxPackage): Record<string, string> {
  const part = xmlPartOf(pkg, workbookIndex(pkg)!.sheets[0]!.partName)!;
  const text = (el: Parameters<typeof child>[0]): string =>
    el?.children.map((n) => (n.type === 'text' ? n.value : text(n))).join('') ?? '';
  const strings = xmlPartOf(pkg, '/xl/sharedStrings.xml')?.root.children ?? [];
  const out: Record<string, string> = {};
  for (const e of sheetIndex(part).cells.values()) {
    const f = child(e.el, 'x:f');
    const raw = text(child(e.el, 'x:v')) || text(child(e.el, 'x:is'));
    const shared = attr(e.el, 't') === 's' ? strings[Number(raw)] : undefined;
    const value = shared?.type === 'element' ? text(shared) : raw;
    out[formatCellRef(e)] = `${f ? `=${text(f)}` : value}|${attr(e.el, 's') ?? 0}`;
  }
  return out;
}

/** The cells of the workbook that the editor saves, opened again. */
function reopened(v: XlsxEditorInstance): Record<string, string> {
  const r = readXlsx(v.save()!);
  if (!r.ok) throw new Error('the saved file did not open');
  return cellsOf(r.pkg);
}

/** The cells that differ between two readings, with the later value. */
function changes(
  before: Record<string, string>,
  after: Record<string, string>
): Record<string, string | null> {
  const refs = new Set([...Object.keys(before), ...Object.keys(after)]);
  return Object.fromEntries(
    [...refs]
      .filter((ref) => before[ref] !== after[ref])
      .sort()
      .map((ref) => [ref, after[ref] ?? null])
  );
}

const press = (el: HTMLElement, key: string, init = {}) =>
  el.dispatchEvent(
    new (el.ownerDocument.defaultView as unknown as typeof globalThis).KeyboardEvent('keydown', {
      key,
      bubbles: true,
      cancelable: true,
      ...init,
    })
  );

describe('a filtered list', () => {
  test('Shift+Down and Delete clear the two shown cells only, in one undo step', async () => {
    const { viewer: v, scroller, live } = await mount(FILTERED);
    const before = reopened(v);
    pick(v, 'C2');
    press(scroller, 'ArrowDown', { shiftKey: true });
    expect(v.snapshot().selection?.range.end).toEqual(at('C6'));
    press(scroller, 'Delete');
    flushEditor(v);
    expect(live()).toContain(en.grid.hiddenKept);
    expect(changes(before, reopened(v))).toEqual({ C2: '|1', C6: '|1' });
    expect(v.undo().ok).toBe(true);
    expect(reopened(v)).toEqual(before);
    expect(v.snapshot().canUndo).toBe(false);
  });

  test('the clear commands of the menus keep the hidden cells and their formats', async () => {
    for (const [id, cleared] of [
      ['clear.contents', '|1'],
      ['clear.formats', null],
      ['clear.all', null],
    ] as const) {
      const { viewer: v } = await mount(FILTERED);
      const before = reopened(v);
      pick(v, 'C2', 'C10');
      expect(runToolbarCommand(v, id).ok).toBe(true);
      const diff = changes(before, reopened(v));
      expect(Object.keys(diff)).toEqual(['C10', 'C2', 'C6', 'C7']);
      if (id === 'clear.formats') expect(diff.C2).toBe('20|0');
      else expect(diff.C2).toBe(cleared);
    }
  });

  test('a clear of a whole column keeps the hidden cells', async () => {
    const { viewer: v } = await mount(FILTERED);
    const before = reopened(v);
    v.select({ row: 0, col: 0 }, { row: 1_048_575, col: 0 });
    expect(v.clearValues().ok).toBe(true);
    expect(Object.keys(changes(before, reopened(v)))).toEqual(
      ['A1', 'A10', 'A12', 'A2', 'A6', 'A7'].sort()
    );
  });

  test('two lines of text go to the next two shown cells', async () => {
    const { viewer: v } = await mount(FILTERED);
    const before = reopened(v);
    pick(v, 'C2');
    expect(v.paste({ text: '9.1\n9.2\n' }).ok).toBe(true);
    expect(changes(before, reopened(v))).toEqual({ C2: '9.1|1', C6: '9.2|1' });
    expect(v.snapshot().selection?.range).toEqual({ start: at('C2'), end: at('C6') });
    v.undo();
    expect(reopened(v)).toEqual(before);
    v.redo();
    expect(changes(before, reopened(v))).toEqual({ C2: '9.1|1', C6: '9.2|1' });
  });

  test('a copy exports the shown rows, and its paste keeps their formulas', async () => {
    const { viewer: v, live } = await mount(FILTERED);
    pick(v, 'A2', 'D7');
    const copied = v.copy();
    if (!copied.ok) throw new Error(copied.refusal.code);
    expect(copied.content.text).toBe(
      'bed 2\tfern\t20.00\t40\r\nbed 6\tfern\t60.00\t120\r\nbed 7\tfern\t70.00\t140'
    );
    expect(live()).toBe('Copied A2:D7 without its hidden cells.');
    const before = reopened(v);
    pick(v, 'F12');
    expect(v.paste(copied.content).ok).toBe(true);
    const diff = changes(before, reopened(v));
    expect(Object.keys(diff).length).toBe(12);
    // Each formula moves by the offset of its own cell: D6 to I13, D7 to I14.
    expect([diff.I12, diff.I13, diff.I14]).toEqual(['=H12*2|0', '=H13*2|0', '=H14*2|0']);
  });

  test('a paste of a copy inside the list writes shown rows only', async () => {
    const { viewer: v } = await mount(FILTERED);
    const before = reopened(v);
    pick(v, 'C6', 'D7');
    const copied = v.copy();
    if (!copied.ok) throw new Error(copied.refusal.code);
    pick(v, 'C2');
    expect(v.paste(copied.content).ok).toBe(true);
    const diff = changes(before, reopened(v));
    expect(diff.C2).toBe('60|1');
    expect(diff.C6).toBe('70|1');
    // D2 and D6 keep their text, because each formula moved with its row.
    expect(Object.keys(diff)).toEqual(['C2', 'C6']);
  });

  test('a cut moves the shown cells and leaves the hidden ones', async () => {
    for (const target of ['F2', 'C6']) {
      const { viewer: v, live } = await mount(FILTERED);
      const before = reopened(v);
      pick(v, 'C2', 'C7');
      const cut = v.cut();
      if (!cut.ok) throw new Error(cut.refusal.code);
      expect(cut.content.text).toBe('20.00\r\n60.00\r\n70.00');
      expect(live()).toContain('without its hidden cells');
      expect(reopened(v)).toEqual(before);
      pick(v, target);
      expect(v.paste(cut.content).ok).toBe(true);
      expect(changes(before, reopened(v))).toEqual(
        target === 'F2'
          ? { C2: null, C6: null, C7: null, F2: '20|1', F6: '60|1', F7: '70|1' }
          : { C2: null, C6: '20|1', C7: '60|1', C10: '70|1' }
      );
      v.undo();
      expect(reopened(v)).toEqual(before);
    }
  });

  test('a format and a decimal step change the shown cells only', async () => {
    const { viewer: v } = await mount(FILTERED);
    const before = reopened(v);
    pick(v, 'C2', 'C10');
    expect(v.toggleFormat('bold').ok).toBe(true);
    expect(Object.keys(changes(before, reopened(v)))).toEqual(['C10', 'C2', 'C6', 'C7']);
    v.undo();
    expect(runToolbarCommand(v, 'number.increaseDecimals').ok).toBe(true);
    expect(Object.keys(changes(before, reopened(v)))).toEqual(['C10', 'C2', 'C6', 'C7']);
    v.undo();
    const outline = v.applyFormat({ borders: { edges: 'outline' } });
    expect(outline.ok ? '' : outline.refusal.code).toBe('hidden-ranges');
    expect(reopened(v)).toEqual(before);
  });
});

describe('rows and columns that a user hid', () => {
  test('a clear, a paste, and a copy skip the hidden row and column', async () => {
    const { viewer: v } = await mount(MANUAL);
    const before = reopened(v);
    pick(v, 'A1', 'C5');
    const copied = v.copy();
    expect(copied.ok && copied.content.text.split('\r\n').map((l) => l.split('\t').length)).toEqual(
      [2, 2, 2]
    );
    expect(v.clearAll().ok).toBe(true);
    expect(Object.keys(changes(before, reopened(v)))).toEqual(['A1', 'A2', 'A5', 'C1', 'C2', 'C5']);
    v.undo();
    pick(v, 'A2');
    expect(v.paste({ text: '1\t2\n3\t4' }).ok).toBe(true);
    expect(changes(before, reopened(v))).toEqual({ A2: '1|2', C2: '2|2', A5: '3|2', C5: '4|2' });
  });

  test('the content of a merged range that shows is cleared, also from a hidden row', async () => {
    const { viewer: v } = await mount(MANUAL);
    const before = reopened(v);
    pick(v, 'E9');
    expect(v.clearValues().ok).toBe(true);
    expect(changes(before, reopened(v))).toEqual({ E8: null });
  });

  test('a delete of rows or columns with a hidden one is refused whole', async () => {
    const { viewer: v } = await mount({ ...MANUAL, merges: [] });
    const before = reopened(v);
    pick(v, 'A2', 'A5');
    const rows = v.deleteRows();
    expect(rows.ok ? '' : rows.refusal.code).toBe('hidden-delete');
    pick(v, 'A1', 'C1');
    const cols = v.deleteColumns();
    expect(cols.ok ? '' : cols.refusal.code).toBe('hidden-delete');
    expect(reopened(v)).toEqual(before);
    expect(v.snapshot().canUndo).toBe(false);
    pick(v, 'A1', 'A2');
    expect(v.deleteRows().ok).toBe(true);
    expect(reopened(v).B1).toBe('31|2');
  });

  test('a merge that would remove a hidden value is refused, also with dropValues', async () => {
    const { viewer: v } = await mount(MANUAL);
    const before = reopened(v);
    pick(v, 'A2', 'A5');
    for (const options of [undefined, { dropValues: true }]) {
      const r = v.mergeCells(options);
      expect(r.ok ? null : r.refusal).toEqual({ code: 'hidden-merge', subject: 'A3' });
    }
    expect(reopened(v)).toEqual(before);
  });
});

describe('a selection that shows no cell', () => {
  test('each command is refused before it changes or exports a cell', async () => {
    const { viewer: v, live } = await mount(FILTERED);
    const before = reopened(v);
    pick(v, 'C3', 'C5');
    const revision = v.snapshot().revision;
    const runs = {
      clearValues: () => v.clearValues(),
      clearFormats: () => v.clearFormats(),
      clearAll: () => v.clearAll(),
      copy: () => v.copy(),
      cut: () => v.cut(),
      paste: () => v.paste({ text: '1' }),
      bold: () => v.toggleFormat('bold'),
      decimals: () => runToolbarCommand(v, 'number.increaseDecimals'),
    };
    for (const [name, run] of Object.entries(runs)) {
      const r = run();
      expect([name, r.ok ? '' : r.refusal.code]).toEqual([name, 'hidden-cells']);
      const text = name === 'cut' ? en.editing.cutRefused : en.editing.refused;
      expect(live()).toBe(text['hidden-cells']);
    }
    expect(v.snapshot().revision).toBe(revision);
    expect(reopened(v)).toEqual(before);
  });

  test('a delete of rows whose first row is hidden names the hidden rows', () => {
    const t = (key: string) =>
      key.split('.').reduce<unknown>((n, k) => (n as Record<string, unknown>)[k], en) as string;
    expect(refusalText({ code: 'hidden-delete' }, t)).toContain('Nothing was deleted');
    expect(refusalText({ code: 'hidden-merge' }, t)).not.toContain('{subject}');
  });
});

describe('many shown parts', () => {
  /** Every second row of `count` hidden. */
  const striped = (count: number, cell = (r: number) => c(`A${r}`, r, { s: 1 })): FixtureSheet => ({
    name: 'Stripes',
    rows: Array.from({ length: count }, (_, i) =>
      row(i + 1, [cell(i + 1)], i % 2 ? HIDDEN : '')
    ).join(''),
  });

  test('a clear and a format of 60 parts are one undo step and keep the hidden rows', async () => {
    const { viewer: v } = await mount(striped(120));
    const before = reopened(v);
    for (const run of [
      () => v.clearValues(),
      () => v.clearFormats(),
      () => v.clearAll(),
      () => v.toggleFormat('italic'),
    ]) {
      pick(v, 'A1', 'A120');
      expect(run().ok).toBe(true);
      const changed = Object.keys(changes(before, reopened(v)));
      expect(changed.length).toBe(60);
      expect(changed.every((ref) => at(ref).row % 2 === 0)).toBe(true);
      v.undo();
      expect(v.snapshot().canUndo).toBe(false);
      expect(reopened(v)).toEqual(before);
    }
  });

  test('a cut of 60 parts keeps the hidden rows', async () => {
    const { viewer: v } = await mount(striped(120));
    const before = reopened(v);
    pick(v, 'A1', 'A120');
    const cut = v.cut();
    if (!cut.ok) throw new Error(cut.refusal.code);
    pick(v, 'C1');
    expect(v.paste(cut.content).ok).toBe(true);
    const diff = changes(before, reopened(v));
    expect(Object.keys(diff).length).toBe(120);
    expect(Object.keys(diff).every((ref) => at(ref).row % 2 === 0)).toBe(true);
  });

  test('a clear of a shared formula in many parts keeps the formulas of the hidden rows', async () => {
    const sheet = striped(120, (r) =>
      r === 1
        ? '<c r="A1"><f t="shared" ref="A1:A120" si="0">B1</f><v>0</v></c>'
        : `<c r="A${r}"><f t="shared" si="0"/><v>0</v></c>`
    );
    const { viewer: v } = await mount(sheet);
    pick(v, 'A1', 'A120');
    expect(v.clearValues().ok).toBe(true);
    const hidden = Array.from({ length: 60 }, (_, i) => 2 * i + 2);
    expect(reopened(v)).toEqual(Object.fromEntries(hidden.map((r) => [`A${r}`, `=B${r}|0`])));
    expect(v.undo().ok).toBe(true);
    expect(reopened(v).A1).toBe('=B1|0');
    expect(v.snapshot().canUndo).toBe(false);
  });
});

describe('a frozen band', () => {
  /** The band is rows 4 and 5, so rows 1 to 3 are out of the window. A filter hides row 2. */
  const BAND: FixtureSheet = {
    name: 'Band',
    rows: [1, 2, 3, 4, 5, 6].map((r) => row(r, [c(`A${r}`, r)], r === 2 ? HIDDEN : '')).join(''),
    viewAttrs: 'topLeftCell="A4"',
    viewChildren: '<pane ySplit="2" topLeftCell="A6" state="frozen"/>',
  };

  test('an edit changes the rows before the band, and not a hidden row there', async () => {
    const { viewer: v } = await mount(BAND);
    const before = reopened(v);
    pick(v, 'A1', 'A4');
    const copy = v.copy();
    expect(copy.ok && copy.content.text).toBe('1\r\n3\r\n4');
    expect(v.clearValues().ok).toBe(true);
    expect(changes(before, reopened(v))).toEqual({ A1: null, A3: null, A4: null });
    v.undo();
    pick(v, 'A3', 'A4');
    expect(v.deleteRows().ok).toBe(true);
    v.undo();
    pick(v, 'A1', 'A3');
    const r = v.deleteRows();
    expect(r.ok ? '' : r.refusal.code).toBe('hidden-delete');
    expect(reopened(v)).toEqual(before);
  });
});

describe('a connected editor', () => {
  test('a clear and a paste send only the shown cells', async () => {
    const { viewer: v, scroller } = await mount(FILTERED);
    const sent: ClientMessage[] = [];
    const r = connectEditor(v, {
      transport: { send: (m) => sent.push(m) },
      scheduler: new ManualScheduler(),
    });
    if (!r.ok) throw new Error(r.code);
    r.connection.receive(opened(1));
    pick(v, 'C2', 'C6');
    press(scroller, 'Delete');
    pick(v, 'A2');
    expect(v.paste({ text: 'x\ny' }).ok).toBe(true);
    const refs = r.connection
      .state()
      .pending.map((p) => (p.command.kind === 'edit' ? p.command.ops.map((o) => o.ref) : []));
    expect(refs).toEqual([
      ['C2', 'C6'],
      ['A2', 'A6'],
    ]);
    pick(v, 'C3', 'C5');
    expect(v.clearValues().ok).toBe(false);
    expect(r.connection.state().pending.length).toBe(2);
  });
});

describe('the state and the store', () => {
  test('a blocker in a hidden cell alone leaves the clear and format controls enabled', async () => {
    const { viewer: v } = await mount({
      name: 'S',
      rows:
        row(1, [c('A1', 1)]) +
        row(2, ['<c r="A2"><f t="array" ref="A2:A2">B2</f><v>0</v></c>'], HIDDEN) +
        row(3, [c('A3', 3)]),
    });
    pick(v, 'A1', 'A3');
    expect(toolbarCommandState(v.snapshot(), 'clear.contents').enabled).toBe(true);
    expect(v.clearValues().ok).toBe(true);
    expect(reopened(v)).toEqual({ A2: '=B2|0' });
  });

  test('a typed op of the store still names every cell of its range', () => {
    const r = readXlsx(buildXlsx({ sheets: [FILTERED], styles: STYLES }));
    if (!r.ok) throw new Error('open');
    const store = new WorkbookDocumentStore(r.pkg);
    store.transact([{ op: 'clearValues', sheet: 'Plants', ref: 'C2:C6' }]);
    const cells = cellsOf(store.package);
    expect(['C2', 'C3', 'C4', 'C5', 'C6'].map((ref) => cells[ref])).toEqual(Array(5).fill('|1'));
  });

  test('the shown runs read the lines that exist, also with a zero default height', () => {
    const runs = (sheet: Partial<FixtureSheet>, axis: 'row' | 'col', last: number) => {
      const r = readXlsx(buildXlsx({ sheets: [{ name: 'S', rows: '', ...sheet }] }));
      if (!r.ok) throw new Error('open');
      const part = xmlPartOf(r.pkg, workbookIndex(r.pkg)!.sheets[0]!.partName)!;
      return [...shownRuns(sheetIndex(part), axis, 0, last)].map((x) => [x.first, x.last]);
    };
    expect(runs({ rows: row(3, [], HIDDEN) }, 'row', 1_048_575)).toEqual([
      [0, 1],
      [3, 1_048_575],
    ]);
    expect(
      runs(
        {
          formatPr: 'defaultRowHeight="0" customHeight="1"',
          rows: row(3, [], 'ht="15"') + row(4, [], 'ht="15"') + row(9, []),
        },
        'row',
        1_048_575
      )
    ).toEqual([[2, 3]]);
    expect(runs({ cols: `<cols><col min="2" max="4" ${HIDDEN}/></cols>` }, 'col', 16_383)).toEqual([
      [0, 0],
      [4, 16_383],
    ]);
    const frozen = {
      viewAttrs: 'topLeftCell="A4"',
      viewChildren: '<pane ySplit="1" topLeftCell="A5" state="frozen"/>',
    };
    // A row before a frozen band is out of the window, not hidden.
    expect(runs(frozen, 'row', 9)).toEqual([[0, 9]]);
    expect(cellKey(0, 0)).toBe(0);
  });
});
