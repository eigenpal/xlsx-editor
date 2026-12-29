// A paste of one cell over a larger selection fills each shown cell (design D2 of the change
// `workbook-structure-editing`): the moved formulas, the formats, one undo step, the bounds, and
// each refusal, which writes no cell. A relative reference moves and a `$` reference stays
// (ECMA-376 Part 1, 18.17.2.3.1, `x:f`, `CT_CellFormula`, 18.3.1.40).

import { afterEach, describe, expect, test } from 'bun:test';
import { buildXlsx, c, row, type FixtureSheet } from '../../../../../scripts/fixtures/builder.ts';
import {
  attr,
  child,
  formatCellRef,
  parseCellRef,
  readXlsx,
  sheetIndex,
  workbookIndex,
  xmlPartOf,
  type XlsxPackage,
} from '../../store/index.ts';
import { MAX_FILL_FORMULA_TEXT } from '../paste-place.ts';
import { ManualScheduler, opened } from '../connection/__tests__/harness.ts';
import { MAX_COMMAND_OPS } from '../connection/inputs.ts';
import { editingOf } from '../editing-registry.ts';
import { englishText } from '../english.ts';
import {
  connectEditor,
  refusalText,
  type EditRefusalCode,
  type ClientMessage,
  type EditResult,
  type XlsxEditorInstance,
} from '../index.ts';
import { flushEditor } from './flush-editor.ts';
import { mountConnected } from './connected-mount.ts';

const viewers: XlsxEditorInstance[] = [];
afterEach(() => {
  for (const v of viewers.splice(0)) v.destroy();
});

const STYLES = {
  cellXfs: [
    '<xf numFmtId="4" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>',
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyProtection="1"><protection locked="0"/></xf>',
  ],
};

const FORMULA = '<c r="D20" s="1"><f>$C20*(1+D$19)</f><v>110</v></c>';
const plan = (attrs22 = '', d20 = FORMULA) =>
  [
    row(19, [c('D19', 0.1), c('E19', 0.2), c('F19', 0.3)]),
    row(20, [c('C20', 100), d20]),
    row(21, [c('C21', 200)]),
    row(22, [c('C22', 300), c('E22', 'kept')], attrs22),
    row(23, [c('C23', 400)]),
  ].join('');

const at = (ref: string) => {
  const { row: r, col } = parseCellRef(ref)!;
  return { row: r, col };
};

/** The formula or stored value, and the format index, of each cell of the sheet `n`. */
function cells(pkg: XlsxPackage, n = 0): Record<string, string> {
  const part = xmlPartOf(pkg, workbookIndex(pkg)!.sheets[n]!.partName)!;
  const out: Record<string, string> = {};
  for (const e of sheetIndex(part).cells.values()) {
    const f = child(e.el, 'x:f')?.children[0];
    const v = child(e.el, 'x:v')?.children[0];
    const text = f?.type === 'text' ? `=${f.value}` : v?.type === 'text' ? v.value : '';
    out[formatCellRef(e)] = `${text}|${attr(e.el, 's') ?? 0}`;
  }
  return out;
}

async function mount(...sheets: (Partial<FixtureSheet> & { rows: string })[]) {
  const bytes = buildXlsx({
    sheets: sheets.map((s, i) => ({ name: i ? `S${i + 1}` : 'S', ...s })),
    styles: STYLES,
  });
  const { viewer, scroller } = await mountConnected(viewers, bytes);
  const select = (range: string) => {
    const [from, to] = range.split(':');
    viewer.select(at(from!), at(to ?? from!));
    flushEditor(viewer);
  };
  return {
    viewer,
    select,
    live: () => scroller.ownerDocument.querySelector('[aria-live]')?.textContent?.trim() ?? '',
    held: (n = 0) => cells(editingOf(viewer)!.target!.pkg, n),
    selected: () => {
      const { start, end } = viewer.snapshot().selection!.range;
      return `${formatCellRef(start)}:${formatCellRef(end)}`;
    },
    copy: (ref: string, cut = false) => {
      select(ref);
      const r = cut ? viewer.cut() : viewer.copy();
      if (!r.ok) throw new Error(r.refusal.code);
      return r.content;
    },
  };
}
type Mounted = Awaited<ReturnType<typeof mount>>;

const code = (r: EditResult) => (r.ok ? null : r.refusal.code);

/** A refused paste keeps the workbook, the selection, and the history as they were. */
function refuses(
  m: Mounted,
  range: string,
  data: { token?: string; text?: string },
  why: EditRefusalCode
) {
  m.select(range);
  const { pkg } = editingOf(m.viewer)!.target!;
  const undo = m.viewer.snapshot().canUndo;
  const selection = m.selected();
  expect(code(m.viewer.paste(data))).toBe(why);
  expect(editingOf(m.viewer)!.target!.pkg).toBe(pkg);
  expect(m.selected()).toBe(selection);
  expect(m.viewer.snapshot().canUndo).toBe(undo);
}

const COLS = ['D', 'E', 'F'];
const filled = (rows: number[]) =>
  Object.fromEntries(
    rows.flatMap((r) => COLS.map((col) => [`${col}${r}`, `=$C${r}*(1+${col}$19)|1`]))
  );

describe('one copied cell fills the selection', () => {
  // The active cell can be any corner: the fill covers the whole range.
  for (const range of ['D20:F23', 'F23:D20'])
    test(`moves the formula for each cell of ${range}, in one undo step`, async () => {
      const m = await mount({ rows: plan() });
      const before = m.held();
      const { token, text } = m.copy('D20');
      m.select(range);
      expect(m.viewer.paste({ token, text })).toEqual({ ok: true });
      expect(m.held()).toEqual({ ...before, ...filled([20, 21, 22, 23]) });
      expect(m.selected()).toBe('D20:F23');
      expect(m.viewer.undo()).toEqual({ ok: true });
      expect(m.held()).toEqual(before);
      expect(m.selected()).toBe('D20:F23');
      expect(m.viewer.snapshot().canUndo).toBe(false);
      m.select('A1');
      expect(m.viewer.redo()).toEqual({ ok: true });
      expect(m.held()).toMatchObject(filled([20, 21, 22, 23]));
      expect(m.selected()).toBe('D20:F23');
      const saved = readXlsx(m.viewer.save()!);
      if (!saved.ok) throw new Error('save');
      expect(cells(saved.pkg)).toEqual(m.held());
    });

  test('a range that does not hold the source gets every reference moved', async () => {
    const m = await mount({ rows: plan('', '<c r="D20"><f>C20+$C$19</f></c>') });
    const { token } = m.copy('D20');
    m.select('G21:H22');
    expect(m.viewer.paste({ token })).toEqual({ ok: true });
    expect(m.held()).toMatchObject({
      G21: '=F21+$C$19|0',
      H21: '=G21+$C$19|0',
      G22: '=F22+$C$19|0',
      H22: '=G22+$C$19|0',
    });
  });

  test('a fill on another sheet moves the formula there', async () => {
    const m = await mount({ rows: plan() }, { rows: row(1, [c('A1', 1)]) });
    const { token } = m.copy('D20');
    m.viewer.setActiveSheet(1);
    m.select('D21:E22');
    expect(m.viewer.paste({ token })).toEqual({ ok: true });
    expect(m.held(1)).toMatchObject({
      D21: '=$C21*(1+D$19)|1',
      E21: '=$C21*(1+E$19)|1',
      D22: '=$C22*(1+D$19)|1',
      E22: '=$C22*(1+E$19)|1',
    });
  });

  test('an unchanged source keeps its rich text and its outline; the others get plain text', async () => {
    const rich = '<c r="A1" t="inlineStr"><is><r><t>ab</t></r><r><t>cd</t></r></is></c>';
    const m = await mount({ rows: row(1, [rich]) });
    const source = () => {
      const { pkg } = editingOf(m.viewer)!.target!;
      const part = xmlPartOf(pkg, workbookIndex(pkg)!.sheets[0]!.partName)!;
      return [...sheetIndex(part).cells.values()][0]!.el;
    };
    const { token } = m.copy('A1');
    const el = source();
    m.select('A1:A3');
    expect(m.viewer.paste({ token })).toEqual({ ok: true });
    expect(source()).toBe(el);
    m.select('A3');
    expect(m.viewer.snapshot().activeCell?.content).toBe('abcd');
    // The copy still waits, so the next fill works too.
    m.select('B1:B2');
    expect(m.viewer.paste({ token })).toEqual({ ok: true });
    m.select('B2');
    expect(m.viewer.snapshot().activeCell?.content).toBe('abcd');
  });

  test('a source that changed after the copy takes the copied value', async () => {
    const m = await mount({ rows: row(1, [c('A1', 1)]) });
    const { token } = m.copy('A1');
    expect(m.viewer.enterValue('9', at('A1'))).toEqual({ ok: true });
    m.select('A1:A2');
    expect(m.viewer.paste({ token })).toEqual({ ok: true });
    expect(m.held()).toEqual({ A1: '1|0', A2: '1|0' });
  });

  test('an empty copied cell clears the selection', async () => {
    const m = await mount({ rows: row(1, [c('A1', 1), c('B1', 2)]) });
    const { token } = m.copy('C1');
    m.select('A1:B1');
    expect(m.viewer.paste({ token })).toEqual({ ok: true });
    m.select('A1');
    expect(m.viewer.snapshot().activeCell?.content).toBe('');
    m.select('B1');
    expect(m.viewer.snapshot().activeCell?.content).toBe('');
  });

  test('a pending cut moves one cell, and the next paste fills', async () => {
    const m = await mount({ rows: row(1, [c('A1', 5)]) });
    const { token } = m.copy('A1', true);
    m.select('C1:D2');
    expect(m.viewer.paste({ token })).toEqual({ ok: true });
    expect(m.selected()).toBe('C1:C1');
    const moved = m.held();
    expect(moved.C1).toBe('5|0');
    expect(moved.A1 ?? '|0').toBe('|0');
    expect(moved.D2).toBeUndefined();
    m.select('C1:D2');
    expect(m.viewer.paste({ token })).toEqual({ ok: true });
    expect(m.held()).toMatchObject({ C1: '5|0', D1: '5|0', C2: '5|0', D2: '5|0' });
  });

  test('a copy of several cells still pastes once', async () => {
    const m = await mount({ rows: row(1, [c('A1', 1), c('B1', 2)]) });
    const { token } = m.copy('A1:B1');
    m.select('C1:F2');
    expect(m.viewer.paste({ token })).toEqual({ ok: true });
    expect(m.selected()).toBe('C1:D1');
  });
});

describe('hidden cells in a filled selection', () => {
  test('a hidden row and a hidden column keep their cells, and the live region says so', async () => {
    const m = await mount({
      rows: plan('hidden="1"'),
      cols: '<cols><col min="5" max="5" width="9" hidden="1"/></cols>',
    });
    const before = m.held();
    const { token } = m.copy('D20');
    m.select('D20:F23');
    expect(m.viewer.paste({ token })).toEqual({ ok: true });
    const shown = Object.entries(filled([20, 21, 23])).filter(([ref]) => ref[0] !== 'E');
    expect(m.held()).toEqual({ ...before, ...Object.fromEntries(shown) });
    flushEditor(m.viewer);
    expect(m.live()).toContain(englishText('grid.hiddenKept'));
    expect(m.viewer.undo()).toEqual({ ok: true });
    expect(m.held()).toEqual(before);
  });

  test('a selection with one shown cell writes that cell', async () => {
    const m = await mount({ rows: plan('hidden="1"') });
    m.select('E22:E23');
    expect(m.viewer.paste({ text: '=C23' })).toEqual({ ok: true });
    expect(m.held()).toMatchObject({ E22: m.held().E22!, E23: '=C23|0' });
    expect(m.held().E22).not.toBe('=C23|0');
  });

  test('a selection with no shown cell is refused', async () => {
    const m = await mount({ rows: plan('hidden="1"') });
    const { token } = m.copy('D20');
    refuses(m, 'D22:F22', { token }, 'hidden-cells');
  });
});

describe('a refused fill writes no cell', () => {
  test('a merged range in the selection', async () => {
    const m = await mount({ rows: plan(), merges: ['E21:F21'] });
    const { token } = m.copy('D20');
    refuses(m, 'D20:F23', { token }, 'merged-range');
    refuses(m, 'D20:F23', { text: '5' }, 'merged-range');
  });

  test('a reference of one cell that leaves the sheet', async () => {
    const m = await mount({ rows: row(3, ['<c r="B3"><f>A1</f></c>']) });
    const { token } = m.copy('B3');
    refuses(m, 'B2:C5', { token }, 'paste-reference-outside');
  });

  test('a locked cell, also when it is the source itself', async () => {
    const m = await mount({
      rows: row(1, [c('A1', 1), c('B1', 2, { s: 2 }), c('C1', 3, { s: 2 }), c('D1', 4)]),
      beforeMerges: '<sheetProtection sheet="1"/>',
    });
    const open = m.copy('B1').token;
    refuses(m, 'B1:D1', { token: open }, 'locked');
    refuses(m, 'B1:D1', { text: '5' }, 'locked');
    const locked = m.copy('A1').token;
    refuses(m, 'A1:B1', { token: locked }, 'locked');
    // Every cell of this range is open, so the control still lets a paste through.
    m.select('B1:C1');
    expect(m.viewer.paste({ token: m.copy('B1').token }).ok).toBe(true);
    m.select('B1:C1');
    expect(m.viewer.paste({ text: '7' })).toEqual({ ok: true });
    expect(m.held()).toMatchObject({ B1: '7|2', C1: '7|2' });
  });

  test('more cells than the limit, with no walk of the grid', async () => {
    const m = await mount({ rows: plan() });
    const { token } = m.copy('D20');
    refuses(m, 'A1:A1048576', { token }, 'range-too-large');
    refuses(m, 'A1:XFD1048576', { token }, 'range-too-large');
    refuses(m, 'A1:A16385', { text: '5' }, 'range-too-large');
  });

  test('a formula that is too long for the number of cells', async () => {
    const formula = Array.from({ length: 800 }, () => '$A$1').join('+');
    const m = await mount({ rows: row(1, [`<c r="B1"><f>${formula}</f></c>`]) });
    const { token } = m.copy('B1');
    const cellsAllowed = Math.floor(MAX_FILL_FORMULA_TEXT / formula.length);
    refuses(m, `C1:C${cellsAllowed + 1}`, { token }, 'paste-fill-too-long');
    m.select('C1:C9');
    expect(m.viewer.paste({ token })).toEqual({ ok: true });
    expect(m.held().C9).toBe(`=${formula}|0`);
  });

  test('a whole row is at the limit and fills', async () => {
    const m = await mount({ rows: row(1, [c('A1', 1)]) });
    const { token } = m.copy('A1');
    m.select('A3:XFD3');
    expect(m.viewer.paste({ token })).toEqual({ ok: true });
    expect(Object.keys(m.held()).length).toBe(16385);
    expect(m.held().XFD3).toBe('1|0');
  });
});

describe('plain text of one cell', () => {
  test('a value fills as typed input, in one undo step', async () => {
    const m = await mount({ rows: plan() });
    const before = m.held();
    m.select('G20:H21');
    expect(m.viewer.paste({ text: '12%\n' })).toEqual({ ok: true });
    for (const ref of ['G20', 'H20', 'G21', 'H21']) {
      m.select(ref);
      expect(m.viewer.snapshot().activeCell?.content).toBe('12%');
    }
    expect(m.viewer.undo()).toEqual({ ok: true });
    expect(m.held()).toEqual(before);
  });

  test('formula text is refused with its next step, and one cell takes it', async () => {
    const m = await mount({ rows: plan() });
    refuses(m, 'G20:H21', { text: '=C20*2' }, 'paste-formula-fill');
    const refusal = m.viewer.snapshot().refusal!;
    expect(refusalText(refusal, englishText)).toContain('copy that cell and paste it over');
    m.select('G20');
    expect(m.viewer.paste({ text: '=C20*2' })).toEqual({ ok: true });
    // A marked text is a text, so it fills.
    m.select('G22:H23');
    expect(m.viewer.paste({ text: "'=C20*2" })).toEqual({ ok: true });
    m.select('H23');
    expect(m.viewer.snapshot().activeCell?.content).toContain('=C20*2');
  });
});

describe('a connected session', () => {
  async function connected() {
    const m = await mount({ rows: plan() });
    const sent: ClientMessage[] = [];
    const r = connectEditor(m.viewer, {
      transport: { send: (s) => sent.push(s) },
      scheduler: new ManualScheduler(),
    });
    if (!r.ok) throw new Error(r.code);
    r.connection.receive(opened(1));
    const commands = () => sent.filter((s) => s.kind === 'command');
    return { ...m, connection: r.connection, commands };
  }

  test('a value sends one command with one op for each cell', async () => {
    const e = await connected();
    e.select('G20:H21');
    expect(e.viewer.paste({ text: '5' })).toEqual({ ok: true });
    const [sent, ...more] = e.commands();
    expect(more).toEqual([]);
    if (sent?.kind !== 'command' || sent.command.kind !== 'edit') throw new Error('no edit');
    expect(sent.command.ops.map((op) => 'ref' in op && op.ref)).toEqual([
      'G20',
      'H20',
      'G21',
      'H21',
    ]);
  });

  test('a copied cell and a value past the command limit send nothing', async () => {
    const e = await connected();
    const { token } = e.copy('D20');
    e.select('D20:F23');
    expect(e.viewer.paste({ token }).ok).toBe(false);
    expect(e.connection.state().refusal).toBe('connected-unsupported');
    e.select(`G1:G${MAX_COMMAND_OPS + 1}`);
    expect(e.viewer.paste({ text: '5' }).ok).toBe(false);
    expect(e.connection.state().refusal).toBe('command-too-large');
    expect(e.commands()).toEqual([]);
  });
});
