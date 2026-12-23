// The commands on a selection that hidden rows or columns split into many parts: the result equals
// a cell by cell model, the state gives the refusal of the command, and the work does not grow
// with the number of parts times the cells, columns, or merged ranges of the file. Work is counted,
// not timed. `x:row/@hidden` and `x:col/@hidden` are 18.3.1.73 and 18.3.1.13 of ECMA-376 Part 1.

import { afterEach, describe, expect, test } from 'bun:test';
import { buildXlsx, c, row, type FixtureSheet } from '../../../../../scripts/fixtures/builder.ts';
import { mergeCommandState, toolbarCommandState, type XlsxEditorInstance } from '../index.ts';
import {
  attr,
  child,
  formatCellRef,
  parseCellRef,
  readXlsx,
  sheetIndex,
  workbookIndex,
  xmlPartOf,
  type SheetIndex,
  type XlsxPackage,
} from '../../store/index.ts';
import { editingOf } from '../editing-registry.ts';
import { hiddenLines } from '../sheet-facts.ts';
import { anyShown, shownArrayIn, shownOf } from '../shown-cells.ts';
import { RowItemList } from '../../store/store/row-item-list.ts';
import { mountConnected } from './connected-mount.ts';

let viewers: XlsxEditorInstance[] = [];
afterEach(() => {
  for (const v of viewers) v.destroy();
  viewers = [];
});

const HIDDEN = 'hidden="1"';
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const X14 = 'urn:example:x14';
const STYLES = {
  cellXfs: [
    '<xf numFmtId="2" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>',
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyProtection="1"><protection locked="0"/></xf>',
  ],
};

const ref = (r: number, col: number) => formatCellRef({ row: r, col });
const at = (a: string) => {
  const p = parseCellRef(a)!;
  return { row: p.row, col: p.col };
};
const range = (a: string) => {
  const [from, to = from] = a.split(':');
  return { anchor: at(from!), focus: at(to!) };
};
const pick = (v: XlsxEditorInstance, ...ranges: string[]) =>
  ranges.length === 1
    ? v.select(range(ranges[0]!).anchor, range(ranges[0]!).focus)
    : v.selectRanges(ranges.map(range));

interface Grid {
  readonly rows: number;
  readonly cols: number;
  readonly hiddenRow?: (r: number) => boolean;
  readonly hiddenCol?: (c: number) => boolean;
  readonly cell?: (r: number, col: number) => string | null;
}

const odd = (i: number) => i % 2 === 1;
const never = () => false;

/** A sheet of numbers with format 1, with hidden rows and columns. */
function grid({ rows, cols, hiddenRow = never, hiddenCol = never, cell }: Grid): FixtureSheet {
  const make = cell ?? ((r: number, col: number) => c(ref(r, col), r * cols + col + 1, { s: 1 }));
  const range = (n: number) => Array.from({ length: n }, (_, i) => i);
  const hidden = range(cols).filter(hiddenCol);
  return {
    name: 'Grid',
    ...(hidden.length && {
      cols: `<cols>${hidden.map((n) => `<col min="${n + 1}" max="${n + 1}" width="9" ${HIDDEN}/>`).join('')}</cols>`,
    }),
    rows: range(rows)
      .map((r) =>
        row(
          r + 1,
          range(cols).flatMap((col) => make(r, col) ?? []),
          hiddenRow(r) ? HIDDEN : ''
        )
      )
      .join(''),
  };
}

const mount = async (sheet: FixtureSheet) =>
  (await mountConnected(viewers, buildXlsx({ sheets: [sheet], styles: STYLES }))).viewer;

function indexOf(pkg: XlsxPackage): SheetIndex {
  return sheetIndex(xmlPartOf(pkg, workbookIndex(pkg)!.sheets[0]!.partName)!);
}

/** The value or formula of each cell of the saved workbook, and its format index. */
function saved(v: XlsxEditorInstance): Map<string, string> {
  const r = readXlsx(v.save()!);
  if (!r.ok) throw new Error('the saved file did not open');
  const out = new Map<string, string>();
  for (const e of indexOf(r.pkg).cells.values()) {
    const node = child(e.el, 'x:v')?.children[0];
    out.set(formatCellRef(e), `${node?.type === 'text' ? node.value : ''}|${attr(e.el, 's') ?? 0}`);
  }
  return out;
}

const changed = (a: Map<string, string>, b: Map<string, string>) =>
  [...new Set([...a.keys(), ...b.keys()])].filter((k) => a.get(k) !== b.get(k)).sort();

const code = (r: { ok: boolean; refusal?: { code: string } }) => (r.ok ? '' : r.refusal!.code);

describe('the result of a command on many parts', () => {
  /** A fixed sequence of numbers below 1 (a linear congruential generator). */
  const sequence = (seed: number) => () => (seed = (seed * 48271) % 2147483647) / 2147483647;

  test('a clear, a format, and a cut change the shown cells of a model, and undo restores all', async () => {
    for (const seed of [3, 17, 92]) {
      const next = sequence(seed);
      const rowsHidden = Array.from({ length: 70 }, () => next() < 0.5);
      const colsHidden = Array.from({ length: 10 }, () => next() < 0.4);
      const holes = new Set(Array.from({ length: 90 }, () => Math.floor(next() * 700)));
      const v = await mount(
        grid({
          rows: 70,
          cols: 10,
          hiddenRow: (r) => rowsHidden[r]!,
          hiddenCol: (n) => colsHidden[n]!,
          cell: (r, n) => (holes.has(r * 10 + n) ? null : c(ref(r, n), r * 10 + n + 1, { s: 1 })),
        })
      );
      const before = saved(v);
      const shown = (stored: boolean) => {
        const out: string[] = [];
        for (let r = 2; r < 66; r += 1)
          for (let n = 1; n < 9; n += 1)
            if (!rowsHidden[r] && !colsHidden[n] && (!stored || before.has(ref(r, n))))
              out.push(ref(r, n));
        return out.sort();
      };
      for (const [run, stored] of [
        [() => v.clearValues(), true],
        [() => v.clearFormats(), true],
        [() => v.clearAll(), true],
        [() => v.applyFormat({ bold: true }), false],
      ] as const) {
        pick(v, 'B3:I66');
        expect(code(run())).toBe('');
        expect(changed(before, saved(v))).toEqual(shown(stored));
        v.undo();
        expect(saved(v)).toEqual(before);
      }
      const cut = v.cut();
      if (!cut.ok) throw new Error(cut.refusal.code);
      const top = rowsHidden.indexOf(false, 2);
      pick(v, `M${top + 1}`);
      expect(code(v.paste(cut.content))).toBe('');
      const moved = saved(v);
      expect(changed(before, moved).filter((a) => at(a).col < 10)).toEqual(shown(true));
      const values = (cells: Iterable<string>) =>
        [...cells].filter((x) => !x.startsWith('|')).sort();
      expect(values(moved.values())).toEqual(values(before.values()));
      v.undo();
      expect(saved(v)).toEqual(before);
    }
  });

  test('a format applies to several ranges, also when they overlap', async () => {
    const v = await mount(grid({ rows: 40, cols: 4, hiddenRow: odd }));
    const before = saved(v);
    const shown = (cols: string) =>
      [...cols].flatMap((n) => Array.from({ length: 20 }, (_, i) => `${n}${2 * i + 1}`)).sort();
    for (const [ranges, cols] of [
      [['A1:A40', 'C1:C40'], 'AC'],
      [['A1:B40', 'B1:C40'], 'ABC'],
    ] as const) {
      pick(v, ...ranges);
      expect(v.snapshot().formatRefusal).toBeNull();
      expect(code(v.applyFormat({ bold: true }))).toBe('');
      expect(changed(before, saved(v))).toEqual(shown(cols));
      v.undo();
      expect(saved(v)).toEqual(before);
    }
  });

  test('an outside border is refused when hidden lines split one of several ranges', async () => {
    const hiddenRow = (r: number) => r >= 2 && r <= 4;
    const v = await mount(grid({ rows: 8, cols: 4, hiddenRow }));
    const outline = () => v.applyFormat({ borders: { edges: 'outline' } });
    const before = saved(v);
    pick(v, 'A2:A6', 'C2');
    expect(code(outline())).toBe('hidden-ranges');
    expect(saved(v)).toEqual(before);
    // Each range that shows in one part takes its own outline.
    pick(v, 'A6:A7', 'C2:C5');
    expect(code(outline())).toBe('');
    expect(changed(before, saved(v))).toEqual(['A6', 'A7', 'C2']);
  });

  test('a cell that blocks a command gives one answer for few and for many parts', async () => {
    const wrap = (content: string) =>
      `<mc:AlternateContent xmlns:mc="${MC}" xmlns:x14="${X14}"><mc:Choice Requires="x14">` +
      `${content}</mc:Choice></mc:AlternateContent>`;
    const cells = {
      value: wrap('<v>1</v>'),
      formula: `${wrap('<f>B1</f><v>1</v>')}`,
      master: wrap('<f t="shared" ref="A1:A2" si="0">B1</f><v>1</v>'),
      array: '<f t="array" ref="A7:A7">B1</f><v>1</v>',
    };
    for (const [name, content] of Object.entries(cells)) {
      const answers = async (rows: number, hiddenRow: (r: number) => boolean) => {
        const cell = (r: number) => (r === 6 ? `<c r="A7">${content}</c>` : c(ref(r, 0), r));
        const v = await mount(grid({ rows, cols: 1, hiddenRow, cell }));
        pick(v, `A1:A${rows}`);
        const of = (r: ReturnType<typeof v.clearValues>) => {
          const answer = r.ok ? '' : `${r.refusal.code} ${r.refusal.subject}`;
          if (r.ok) v.undo();
          return answer;
        };
        const cut = v.cut();
        return [
          cut.ok ? '' : `${cut.refusal.code} ${cut.refusal.subject}`,
          of(v.clearValues()),
          of(v.clearAll()),
        ];
      };
      const many = await answers(100, odd);
      expect([name, many]).toEqual([name, await answers(20, odd)]);
      expect(many[0]).not.toBe('');
      // Row 7 hidden, and the other parity shows.
      expect([name, await answers(100, (r) => !odd(r))]).toEqual([name, ['', '', '']]);
    }
  });

  test('more masters of shared formulas than range pieces refuse a clear whole', async () => {
    const v = await mount(
      grid({
        rows: 80,
        cols: 1,
        hiddenRow: odd,
        cell: (r) => `<c r="A${r + 1}"><f t="shared" ref="A${r + 1}" si="${r}">B1</f><v>0</v></c>`,
      })
    );
    pick(v, 'A1:A80');
    const { revision } = v.snapshot();
    expect(clearStates(v)).toEqual({ ...REFUSED, 'clear.formats': null });
    expect(code(v.clearValues())).toBe('hidden-ranges');
    expect(v.snapshot().revision).toBe(revision);
  });
});

/** The disabled reason of each clear control, or null while it is enabled. */
const clearStates = (v: XlsxEditorInstance): Record<string, string | null> =>
  Object.fromEntries(
    (['clear.contents', 'clear.formats', 'clear.all'] as const).map((id) => [
      id,
      toolbarCommandState(v.snapshot(), id).disabledReason?.key ?? null,
    ])
  );
const REFUSED = {
  'clear.contents': 'disabledReason.hiddenRangesClear',
  'clear.formats': 'disabledReason.hiddenRangesClear',
  'clear.all': 'disabledReason.hiddenRangesClear',
};
const ENABLED = { 'clear.contents': null, 'clear.formats': null, 'clear.all': null };

describe('the state of a selection with hidden lines', () => {
  test('a clear of more than 16,384 shown values is refused by the state and the command', async () => {
    // 2,049 shown rows by 8 columns are 16,392 cells, and 2,048 rows are 16,384.
    const v = await mount(grid({ rows: 4098, cols: 8, hiddenRow: odd }));
    pick(v, 'A1:H4098');
    expect(v.snapshot().clearValuesRefusal).toEqual({ code: 'hidden-ranges' });
    expect(clearStates(v)).toEqual(REFUSED);
    for (const run of [() => v.clearValues(), () => v.clearFormats(), () => v.clearAll()])
      expect(code(run())).toBe('hidden-ranges');
    expect(v.snapshot().revision).toBe(0);
    pick(v, 'A1:H4096');
    expect(clearStates(v)).toEqual(ENABLED);
    expect(code(v.clearValues())).toBe('');
    // With no values left, the larger selection has nothing past the limit but its formats.
    pick(v, 'A1:H4098');
    expect(clearStates(v)).toEqual({ ...REFUSED, 'clear.contents': null });
    expect(code(v.clearValues())).toBe('');
  }, 30_000);

  test('a protected sheet refuses a clear of formats of many parts, in the state too', async () => {
    const v = await mount({
      ...grid({ rows: 80, cols: 1, hiddenRow: odd, cell: (r) => c(ref(r, 0), r + 1, { s: 2 }) }),
      beforeMerges: '<sheetProtection sheet="1" formatCells="0"/>',
    });
    pick(v, 'A1:A80');
    expect(clearStates(v)).toEqual({ ...REFUSED, 'clear.contents': null });
    expect(code(v.clearFormats())).toBe('hidden-ranges');
    pick(v, 'A1:A60');
    expect(clearStates(v)).toEqual(ENABLED);
    expect(code(v.clearFormats())).toBe('');
  });

  test('a format of many stored cells applies, and one that adds too many gives its reason', async () => {
    const v = await mount(grid({ rows: 4200, cols: 8, hiddenRow: odd }));
    // 16,800 shown cells, all stored: the format adds none.
    pick(v, 'A1:H4200');
    expect(v.snapshot().formatRefusal).toBeNull();
    expect(code(v.applyFormat({ bold: true }))).toBe('');
    expect(indexOf(editingOf(v)!.target!.pkg).cells.size).toBe(4200 * 8);
    // 2,100 shown rows by 8 columns with no cell.
    pick(v, 'J1:Q4200');
    expect(v.snapshot().formatRefusal).toEqual({ code: 'range-too-large' });
    expect(code(v.applyFormat({ bold: true }))).toBe('range-too-large');
  }, 30_000);

  test('a selection in too many parts gives the same refusal in the state and the command', async () => {
    const v = await mount(
      grid({ rows: 260, cols: 260, hiddenRow: odd, hiddenCol: odd, cell: () => null })
    );
    pick(v, 'A1:IZ260');
    expect(v.snapshot().formatRefusal).toEqual({ code: 'hidden-ranges' });
    expect(toolbarCommandState(v.snapshot(), 'font.bold').disabledReason).toEqual({
      key: 'disabledReason.hiddenRanges',
    });
    expect(code(v.applyFormat({ bold: true }))).toBe('hidden-ranges');
    expect(code(v.clearValues())).toBe('hidden-ranges');
  });

  test('a merge that a hidden value refuses asks no question first', async () => {
    const v = await mount(grid({ rows: 6, cols: 2, hiddenRow: (r) => r === 3 }));
    pick(v, 'A1:A3');
    expect(mergeCommandState(v.snapshot(), 'merge').dropsValuesAt).toBe('A2');
    pick(v, 'A1:A5');
    expect(mergeCommandState(v.snapshot(), 'merge').dropsValuesAt).toBeNull();
    expect(code(v.mergeCells())).toBe('hidden-merge');
  });

  test('a locked cell in a hidden row does not disable a clear of many parts', async () => {
    const sheet = grid({
      rows: 80,
      cols: 1,
      hiddenRow: odd,
      cell: (r) => c(ref(r, 0), r + 1, { s: odd(r) ? 0 : 2 }),
    });
    const v = await mount({ ...sheet, beforeMerges: '<sheetProtection sheet="1"/>' });
    pick(v, 'A1:A80');
    expect(toolbarCommandState(v.snapshot(), 'clear.contents').enabled).toBe(true);
    expect(code(v.clearValues())).toBe('');
    pick(v, 'A2:A3');
    expect(v.snapshot().selectionContentLocked).toBe(false);
  });
});

describe('the work of a command on many parts', () => {
  test('a cut reads the sheet the same number of times for 100 and for 1,000 parts', async () => {
    const passes = async (rows: number) => {
      const v = await mount(grid({ rows, cols: 2, hiddenRow: odd }));
      pick(v, `A1:A${rows}`);
      const { cells } = indexOf(editingOf(v)!.target!.pkg);
      const values = cells.values;
      let calls = 0;
      Object.defineProperty(cells, 'values', {
        configurable: true,
        value: () => {
          calls += 1;
          return values.call(cells);
        },
      });
      expect(code(v.cut())).toBe('');
      return calls;
    };
    const few = await passes(200);
    expect(few).toBeLessThan(10);
    expect(await passes(2000)).toBe(few);
  }, 30_000);

  test('the merged ranges of a file do not repeat the read of its columns', async () => {
    const cols = Array.from(
      { length: 2000 },
      (_, i) => `<col min="${i + 1}" max="${i + 1}" width="9"${i === 0 ? ` ${HIDDEN}` : ''}/>`
    ).join('');
    const read = async (merges: number) => {
      const v = await mount({
        ...grid({ rows: 2 * merges, cols: 2 }),
        cols: `<cols>${cols}</cols>`,
        merges: Array.from({ length: merges }, (_, i) => `A${2 * i + 1}:A${2 * i + 2}`),
      });
      pick(v, `A1:B${2 * merges}`);
      const list = child(indexOf(editingOf(v)!.target!.pkg).root, 'x:cols')!;
      const { children } = list;
      let reads = 0;
      Object.defineProperty(list, 'children', {
        configurable: true,
        enumerable: true,
        get: () => {
          reads += 1;
          return children;
        },
      });
      expect(code(v.copy())).toBe('');
      return reads;
    };
    const few = await read(10);
    expect(few).toBeLessThan(10);
    expect(await read(300)).toBe(few);
  });

  /** Merged pairs of rows with the first one hidden, and `per` array formulas in each row. */
  const arrays = (rows: number, per: number): FixtureSheet => ({
    ...grid({
      rows,
      cols: 1 + per,
      hiddenRow: (r) => !odd(r),
      cell: (r, n) =>
        n === 0
          ? c(ref(r, 0), r + 1)
          : `<c r="${ref(r, n)}"><f t="array" ref="${ref(r, n)}">1</f><v>1</v></c>`,
    }),
    merges: Array.from({ length: rows / 2 }, (_, i) => `A${2 * i + 1}:A${2 * i + 2}`),
  });

  test('the merged ranges and the array ranges of a file do not multiply', () => {
    for (const [rows, per] of [
      [400, 1],
      [4000, 1],
      [4000, 4],
    ] as const) {
      const r = readXlsx(buildXlsx({ sheets: [arrays(rows, per)] }));
      if (!r.ok) throw new Error('open');
      const part = xmlPartOf(r.pkg, workbookIndex(r.pkg)!.sheets[0]!.partName)!;
      const select = (a: string) => {
        const { anchor, focus } = range(a);
        const shown = { start: anchor, end: focus };
        return shownOf(sheetIndex(part), {
          sheetIndex: 0,
          active: anchor,
          anchor,
          range: shown,
        });
      };
      const shown = select(`A1:A${rows}`);
      if (shown.kind !== 'parts') throw new Error(shown.kind);
      expect(shown.parts[0]!.anchors.length).toBe(rows / 2);
      const work = { blocksRead: 0 };
      expect(shownArrayIn(part, shown.parts, work)).toBeUndefined();
      expect(work.blocksRead).toBeGreaterThan(0);
      expect(work.blocksRead).toBeLessThanOrEqual(2 * rows * per);
      const wide = select(`A1:B${rows}`);
      if (wide.kind !== 'parts') throw new Error(wide.kind);
      expect(shownArrayIn(part, wide.parts)).toBe('B2');
    }
  });

  test('a clear reads the array ranges of a file a fixed number of times', async () => {
    const list = RowItemList.prototype as unknown as Record<symbol, () => Iterator<unknown>>;
    const walk = list[Symbol.iterator]!;
    const walks = async (rows: number) => {
      const v = await mount(arrays(rows, 1));
      pick(v, `A1:A${rows}`);
      let calls = 0;
      list[Symbol.iterator] = function (this: RowItemList<unknown>) {
        calls += 1;
        return walk.call(this);
      };
      try {
        expect(code(v.clearValues())).toBe('');
      } finally {
        list[Symbol.iterator] = walk;
      }
      return calls;
    };
    const few = await walks(100);
    expect(few).toBeLessThan(20);
    expect(await walks(1000)).toBe(few);
  });

  test('many searches over the same hidden rows read each row about once', () => {
    const rows = 3000;
    const r = readXlsx(buildXlsx({ sheets: [grid({ rows, cols: 1, hiddenRow: (i) => i > 0 })] }));
    if (!r.ok) throw new Error('open');
    const sheet = indexOf(r.pkg);
    const own = hiddenLines(sheet).own as { row(i: number): boolean };
    const { row: hidden } = own;
    let reads = 0;
    own.row = (i) => {
      reads += 1;
      return hidden(i);
    };
    for (let i = 1; i < 1000; i += 1) expect(anyShown(sheet, 'row', i, rows - 1)).toBe(false);
    for (let i = 1; i < 1000; i += 1) expect(anyShown(sheet, 'row', i, rows)).toBe(true);
    expect(reads).toBeLessThan(3 * rows);
    expect(anyShown(sheet, 'row', 0, 0)).toBe(true);
    expect(anyShown(sheet, 'row', 5, 4)).toBe(false);
  });
});
