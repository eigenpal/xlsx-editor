// A clear of a selection that hidden rows split, while commands of a connected editor wait for
// their receipts. The editor shows the last confirmed cells then, so a clear must also reach a cell
// that a waiting command can fill. The writer here is a second store: it applies each command that
// was sent, in order, so each test compares what the writer holds with what the editor holds. A
// hidden row is `x:row/@hidden` (`CT_Row`, ECMA-376 Part 1, 18.3.1.73).

import { afterEach, describe, expect, test } from 'bun:test';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import {
  child,
  formatCellRef,
  parseCellRef,
  readXlsx,
  sheetIndex,
  WorkbookDocumentStore,
  workbookIndex,
  xmlPartOf,
  type XlsxPackage,
} from '../../store/index.ts';
import { editingOf } from '../editing-registry.ts';
import { GEN, ManualScheduler, opened, receipt } from '../connection/__tests__/harness.ts';
import { MAX_COMMAND_OPS } from '../connection/inputs.ts';
import {
  connectEditor,
  toolbarCommandState,
  type ClientMessage,
  type EditResult,
  type XlsxEditorInstance,
} from '../index.ts';
import { englishText } from '../english.ts';
import { mountConnected } from './connected-mount.ts';

const viewers: XlsxEditorInstance[] = [];
afterEach(() => {
  for (const v of viewers.splice(0)) v.destroy();
});

const at = (ref: string) => {
  const { row: r, col } = parseCellRef(ref)!;
  return { row: r, col };
};

/**
 * A sheet whose even rows are hidden, so rows 1 to `2 * parts - 1` show in `parts` parts. Each row
 * holds its number in column A, except the rows of `blank`. Column B is empty.
 */
const striped = (
  parts: number,
  blank: (r: number) => boolean = () => false,
  merges: string[] = []
) =>
  buildXlsx({
    sheets: [
      {
        name: 'S',
        rows: Array.from({ length: 2 * parts }, (_, i) => i + 1)
          .map((r) => row(r, blank(r) ? [] : [c(`A${r}`, r)], r % 2 ? '' : 'hidden="1"'))
          .join(''),
        merges,
      },
    ],
  });

/** The cells of the first sheet. */
const cellsOf = (pkg: XlsxPackage) =>
  sheetIndex(xmlPartOf(pkg, workbookIndex(pkg)!.sheets[0]!.partName)!).cells;

/** The text of each cell that holds a value or a formula on the first sheet. */
function held(pkg: XlsxPackage): Record<string, string> {
  const out: Record<string, string> = {};
  for (const e of cellsOf(pkg).values()) {
    const node = (child(e.el, 'x:f') ?? child(e.el, 'x:v'))?.children[0];
    if (node?.type === 'text') out[formatCellRef(e)] = node.value;
  }
  return out;
}

/** The same of the workbook that an editor holds now. */
const heldBy = (v: XlsxEditorInstance) => held(editingOf(v)!.target!.pkg);

const read = (bytes: Uint8Array) => {
  const r = readXlsx(bytes);
  if (!r.ok) throw new Error('the workbook did not open');
  return r.pkg;
};

async function connect(bytes: Uint8Array) {
  const { viewer } = await mountConnected(viewers, bytes);
  const writer = new WorkbookDocumentStore(read(bytes));
  const sent: ClientMessage[] = [];
  const r = connectEditor(viewer, {
    transport: { send: (m) => sent.push(m) },
    scheduler: new ManualScheduler(),
  });
  if (!r.ok) throw new Error(r.code);
  const { connection } = r;
  connection.receive(opened(1));
  const waits = () => connection.state().pending.length;
  const flying = () => {
    const m = sent.filter((s) => s.kind === 'command').at(-1);
    if (m?.kind !== 'command') throw new Error('no command');
    return m;
  };
  /** The writer applies the command in flight and answers it. */
  const answer = () => {
    const { command, requestId, baseRevision } = flying();
    expect(baseRevision).toBe(writer.revision + 1);
    const before = writer.revision;
    const done =
      command.kind === 'edit'
        ? writer.transact(command.ops, { baseRevision: before })
        : command.kind === 'undo'
          ? writer.undo()
          : writer.redo();
    if (!done.ok) throw new Error('the writer refused the command');
    const outcome = writer.revision === before ? 'no-op' : 'accepted';
    connection.receive(receipt(requestId, baseRevision, false, outcome));
  };
  /** The writer refuses the command in flight. */
  const refuse = () => {
    const { requestId, baseRevision: revision } = flying();
    const code = 'store-refused';
    connection.receive({ kind: 'refused', generation: GEN, requestId, code, revision });
  };
  /** Answer every waiting command. Returns the cells, which the editor and the writer agree on. */
  const land = () => {
    while (waits()) answer();
    expect(connection.state().mirror).toBe('in-step');
    const cells = held(writer.package);
    expect(heldBy(viewer)).toEqual(cells);
    return cells;
  };
  /** The cells or ranges that the last waiting command names. */
  const writes = () => {
    const command = connection.state().pending.at(-1)?.command;
    return command?.kind === 'edit' ? command.ops.map((o) => o.ref) : (command?.kind ?? null);
  };
  const type = (ref: string, text: string) =>
    expect(viewer.enterValue(text, at(ref))).toEqual({ ok: true });
  const clear = (range: string) => {
    const [from, to] = range.split(':');
    viewer.select(at(from!), at(to!));
    return viewer.clearValues();
  };
  return { viewer, connection, writer, answer, refuse, land, waits, writes, type, clear };
}

/** The cells of `striped(parts)` that stay after a clear of column A: the hidden rows. */
const hiddenRows = (parts: number) =>
  Object.fromEntries(Array.from({ length: parts }, (_, i) => [`A${2 * i + 2}`, `${2 * i + 2}`]));

describe('a clear right after an entry in an empty cell', () => {
  // 32 parts clear as ranges, and more parts clear cell by cell.
  for (const parts of [31, 32, 33, 60]) {
    const all = `A1:A${2 * parts - 1}`;

    test(`clears the entry too, in ${parts} parts, and undo restores it`, async () => {
      const e = await connect(striped(parts, (r) => r === 5));
      e.type('A5', '7');
      expect(e.clear(all)).toEqual({ ok: true });
      expect(e.waits()).toBe(2);
      expect(e.land()).toEqual(hiddenRows(parts));
      expect(e.viewer.undo()).toEqual({ ok: true });
      const before = e.land();
      expect(before.A5).toBe('7');
      expect(Object.keys(before).length).toBe(2 * parts);
      expect(e.viewer.undo()).toEqual({ ok: true });
      expect(e.land().A5).toBeUndefined();
    });

    test(`clears the only value of ${parts} empty parts`, async () => {
      const e = await connect(striped(parts, (r) => r % 2 === 1));
      e.type('A5', '7');
      expect(e.clear(all)).toEqual({ ok: true });
      expect(e.land()).toEqual(hiddenRows(parts));
    });

    test(`clears text that is still in the cell editor, in ${parts} parts`, async () => {
      const e = await connect(striped(parts, (r) => r === 5));
      e.viewer.select(at('A5'));
      expect(e.viewer.setEditText('7')).toEqual({ ok: true });
      expect(e.clear(all)).toEqual({ ok: true });
      expect(e.land()).toEqual(hiddenRows(parts));
    });
  }

  test('names the shown cells with a value and the entry, and no other cell', async () => {
    const e = await connect(striped(40, (r) => r > 3));
    // One entry shows, one is in a hidden row, and one is beside the selection.
    e.type('A9', '7');
    e.type('A10', '8');
    e.type('B9', '9');
    expect(e.clear('A1:A79')).toEqual({ ok: true });
    expect(e.writes()).toEqual(['A1', 'A3', 'A9']);
    expect(e.land()).toEqual({ A2: '2', A10: '8', B9: '9' });
  });

  test('clears a pasted block and a formula, and counts each cell once', async () => {
    const e = await connect(striped(40, (r) => r > 5));
    e.viewer.select(at('A5'));
    expect(e.viewer.paste({ text: '1\n2\n3' })).toEqual({ ok: true });
    e.type('A7', '=A1+1');
    expect(e.clear('A1:A79')).toEqual({ ok: true });
    expect(e.writes()).toEqual(['A1', 'A3', 'A5', 'A7', 'A9']);
    expect(e.land()).toEqual({ A2: '2', A4: '4' });
  });

  test('clears an entry in a merged range that shows from a hidden row, and in a second range', async () => {
    const e = await connect(striped(40, () => true, ['A2:A3']));
    e.type('A2', '7');
    e.type('C5', '8');
    e.type('C6', '9');
    const range = (from: string, to: string) => ({ anchor: at(from), focus: at(to) });
    e.viewer.selectRanges([range('A1', 'A79'), range('C5', 'C7')]);
    expect(e.viewer.clearValues()).toEqual({ ok: true });
    expect(e.writes()).toEqual(['A2', 'C5']);
    expect(e.land()).toEqual({ C6: '9' });
  });

  test('clears the entry when an earlier clear of the same cells is refused', async () => {
    const e = await connect(striped(40, (r) => r > 3));
    e.type('A9', '7');
    expect(e.clear('A9:A11')).toEqual({ ok: true });
    expect(e.clear('A1:A79')).toEqual({ ok: true });
    e.answer();
    e.refuse();
    expect(e.land()).toEqual({ A2: '2' });
  });

  test('changes nothing when the writer refuses the entry', async () => {
    const e = await connect(striped(40, (r) => r % 2 === 1));
    e.type('A9', '7');
    expect(e.clear('A1:A79')).toEqual({ ok: true });
    e.refuse();
    expect(e.land()).toEqual(hiddenRows(40));
    expect(e.connection.state().unconfirmed.map((u) => u.reason)).toEqual(['store-refused']);
  });
});

describe('a clear right after an undo or a redo', () => {
  for (const parts of [32, 33]) {
    const all = `A1:A${2 * parts - 1}`;

    test(`clears the value that the undo gives back, in ${parts} parts`, async () => {
      const e = await connect(striped(parts));
      e.clear('A5:A5');
      e.land();
      expect(e.viewer.undo()).toEqual({ ok: true });
      expect(e.clear(all)).toEqual({ ok: true });
      expect(e.land()).toEqual(hiddenRows(parts));
      expect(e.viewer.undo()).toEqual({ ok: true });
      expect(e.land().A5).toBe('5');
    });

    test(`clears the value that the redo gives back, in ${parts} parts`, async () => {
      const e = await connect(striped(parts, (r) => r === 5));
      e.type('A5', '7');
      e.viewer.undo();
      e.land();
      expect(e.viewer.redo()).toEqual({ ok: true });
      expect(e.clear(all)).toEqual({ ok: true });
      expect(e.land()).toEqual(hiddenRows(parts));
    });
  }

  test('is refused whole past the operations of one edit, and runs after the receipt', async () => {
    const e = await connect(striped(40));
    e.clear('A5:A5');
    e.land();
    e.viewer.undo();
    // 41 rows show from row 1 to row 81, so 25 columns have 1,025 cells.
    const r = e.clear('A1:Y81');
    const refusal = { code: 'not-editable', detail: 'command-too-large' };
    expect(r).toMatchObject({ ok: false, refusal });
    expect(e.connection.state().refusal).toBe('command-too-large');
    expect(e.viewer.snapshot().clearValuesRefusal).toMatchObject(refusal);
    expect(toolbarCommandState(e.viewer.snapshot(), 'clear.contents').enabled).toBe(false);
    expect(e.waits()).toBe(1);
    e.answer();
    e.viewer.select(at('A1'), at('Y81'));
    expect(e.viewer.snapshot().clearValuesRefusal).toBeNull();
    expect(e.viewer.clearValues()).toEqual({ ok: true });
    expect(e.land()).toEqual(hiddenRows(40));
  });

  test('sends each shown cell up to the limit, and adds no cell to the sheet', async () => {
    const e = await connect(striped(33));
    e.clear('A5:A5');
    e.land();
    e.viewer.undo();
    // 33 parts of 31 columns are 1,023 cells.
    e.viewer.select(at('A1'), at('AE65'));
    expect(e.viewer.snapshot().clearValuesRefusal).toBeNull();
    expect(e.viewer.clearValues()).toEqual({ ok: true });
    expect(e.writes()).toHaveLength(1023);
    expect(e.land()).toEqual(hiddenRows(33));
    expect(cellsOf(e.writer.package).size).toBe(33);
  });
});

test('the values and the waiting entries count together toward the limit', async () => {
  const parts = MAX_COMMAND_OPS;
  for (const [entries, ok] of [
    [1, true],
    [2, false],
  ] as const) {
    // 1,023 shown values, and one or two entries in empty cells.
    const e = await connect(striped(parts, (r) => r === 5));
    e.type('A5', '7');
    if (entries === 2) e.type('B5', '8');
    const r = e.clear(`A1:B${2 * parts - 1}`);
    expect(r.ok).toBe(ok);
    expect(e.viewer.snapshot().clearValuesRefusal === null).toBe(ok);
    expect(e.waits()).toBe(ok ? entries + 1 : entries);
    if (ok) expect(e.writes()).toHaveLength(MAX_COMMAND_OPS);
  }
});

test('late receipts give the cells of an editor with no session, for random commands', async () => {
  let seed = 20261222;
  const next = (n: number) => (seed = (seed * 48271) % 2147483647) % n;
  let compared = 0;
  for (let run = 0; run < 50; run += 1) {
    const parts = 32 + next(3);
    const bytes = striped(parts, (r) => (r * 7 + run) % 3 !== 0);
    const e = await connect(bytes);
    const alone = (await mountConnected(viewers, bytes)).viewer;
    const last = 2 * parts - 1;
    let kept = false;
    for (let step = 0; step < 14 && !kept; step += 1) {
      const which = next(6);
      const ref = `${'AB'[next(2)]}${1 + next(last)}`;
      const text = String(100 + next(900));
      const each = (v: XlsxEditorInstance) => {
        if (which < 2) return v.enterValue(text, at(ref));
        if (which === 4) return v.undo();
        if (which === 5) return v.redo();
        v.select(at('A1'), at(`${which === 2 ? 'A' : 'B'}${last}`));
        return v.clearValues();
      };
      if (each(e.viewer).ok) each(alone);
      while (e.waits() > 0 && (e.waits() > 6 || next(4) === 0)) e.answer();
      // A step after a command that changed nothing is kept for the user, so the two differ.
      kept = e.connection.state().unconfirmed.length > 0;
    }
    if (kept) continue;
    const cells = e.land();
    if (e.connection.state().unconfirmed.length > 0) continue;
    expect(cells).toEqual(heldBy(alone));
    compared += 1;
  }
  expect(compared).toBeGreaterThan(20);
});

/** Cell format 1 is not locked. Every other cell of these sheets is locked (`x:protection`, 18.8.33). */
const UNLOCKED =
  '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyProtection="1"><protection locked="0"/></xf>';

interface Guarded {
  /** The odd rows whose cell in column A is locked and empty. */
  readonly gaps?: readonly number[];
  /** More cells of a row: the text of `x:c` elements after column A. */
  readonly more?: (r: number) => string;
  readonly cols?: string;
  readonly rowAttrs?: (r: number) => string;
  readonly merges?: string[];
}

/**
 * A protected sheet that allows formats. Its even rows are hidden and locked, with their number in
 * column A. The odd rows show, with an unlocked number in column A, except the rows of `gaps`.
 */
const guarded = (
  parts: number,
  { gaps = [], more = () => '', cols, rowAttrs = () => '', merges }: Guarded = {}
) =>
  buildXlsx({
    sheets: [
      {
        name: 'S',
        rows: Array.from({ length: 2 * parts }, (_, i) => i + 1)
          .map((r) => {
            const cell = r % 2 ? `<c r="A${r}" s="1"><v>${r}</v></c>` : c(`A${r}`, r);
            const hidden = r % 2 ? '' : 'hidden="1"';
            return row(r, [gaps.includes(r) ? '' : cell, more(r)], `${hidden} ${rowAttrs(r)}`);
          })
          .join(''),
        beforeMerges: '<sheetProtection sheet="1" formatCells="0"/>',
        ...(cols ? { cols: `<cols>${cols}</cols>` } : {}),
        ...(merges ? { merges } : {}),
      },
      { name: 'Out', rows: '' },
    ],
    styles: { cellXfs: [UNLOCKED] },
  });

const lockedAt = (r: EditResult | { readonly ok: boolean }) =>
  'refusal' in r && r.refusal ? [r.refusal.code, r.refusal.lock, r.refusal.command] : null;
const pick = (v: XlsxEditorInstance, ...ranges: string[]) =>
  v.selectRanges(
    ranges.map((range) => {
      const [from, to = from] = range.split(':');
      return { anchor: at(from!), focus: at(to!) };
    })
  );
const clearEnabled = (v: XlsxEditorInstance) =>
  toolbarCommandState(v.snapshot(), 'clear.contents').enabled;

describe('the notice of a refused entry in an empty cell between hidden rows', () => {
  /** The first cell and the count of the refused cells, or null with no notice. */
  const notice = (v: XlsxEditorInstance) => {
    const refused = v.snapshot().editOutcomes?.refused;
    return refused ? [refused.first?.ref, refused.cells] : null;
  };
  const refused = async (bytes: Uint8Array, ...refs: string[]) => {
    const e = await connect(bytes);
    for (const ref of refs) {
      e.type(ref, '7');
      e.refuse();
    }
    expect(notice(e.viewer)).toEqual([refs[0], refs.length]);
    return e;
  };

  for (const parts of [32, 33, 40]) {
    const all = `A1:A${2 * parts - 1}`;

    test(`ends with the receipt of a clear of ${parts} parts, never before`, async () => {
      const e = await refused(
        striped(parts, (r) => r === 5),
        'A5'
      );
      const before = heldBy(e.viewer);
      expect(e.clear(all)).toEqual({ ok: true });
      // The clear names no empty cell past 32 parts.
      if (parts > 32) {
        expect(e.writes()).toHaveLength(parts - 1);
        expect(e.writes()).not.toContain('A5');
      }
      expect(notice(e.viewer)).toEqual(['A5', 1]);
      e.refuse();
      expect(heldBy(e.viewer)).toEqual(before);
      // The refused clear counts the cells that still hold a value.
      expect(notice(e.viewer)).toEqual(['A5', parts]);
      e.clear(all);
      expect(e.land()).toEqual(hiddenRows(parts));
      expect(notice(e.viewer)).toBeNull();
      expect(e.viewer.undo()).toEqual({ ok: true });
      expect(e.land()).toEqual(before);
      expect(e.viewer.redo()).toEqual({ ok: true });
      expect(e.land()).toEqual(hiddenRows(parts));
      expect(notice(e.viewer)).toBeNull();
    });
  }

  test('stays for a hidden cell, a cell beside the selection, and another sheet', async () => {
    const e = await refused(guarded(40), 'A5', 'A6', 'B5', 'A79');
    e.viewer.setActiveSheet(1);
    e.type('A5', '7');
    e.refuse();
    e.viewer.setActiveSheet(0);
    expect(e.clear('A1:A77')).toEqual({ ok: true });
    e.land();
    // A6 is hidden, and B5, A79, and A5 of the other sheet are outside the clear.
    expect(notice(e.viewer)).toEqual(['A6', 4]);
  });

  test('stays for a newer refused entry in the same cell', async () => {
    const e = await refused(
      striped(40, (r) => r === 5),
      'A5'
    );
    e.clear('A1:A79');
    e.type('A5', '8');
    e.answer();
    expect(notice(e.viewer)).toBeNull();
    e.refuse();
    expect(notice(e.viewer)).toEqual(['A5', 1]);
  });

  test('ends with a clear of empty cells, which sends nothing, only while connected', async () => {
    const e = await refused(
      striped(40, (r) => r % 2 === 1),
      'A5',
      'B5'
    );
    e.connection.channelDown();
    expect(e.clear('A1:A79')).toEqual({ ok: true });
    expect(notice(e.viewer)).toEqual(['A5', 2]);
    e.connection.channelUp();
    e.connection.receive(opened(1));
    expect(e.clear('A1:A79')).toEqual({ ok: true });
    expect(e.waits()).toBe(0);
    expect(notice(e.viewer)).toEqual(['B5', 1]);
  });

  for (const parts of [4, 33])
    test(`ends for a locked empty cell in ${parts} parts, which the clear leaves out`, async () => {
      const e = await refused(guarded(parts, { gaps: [5] }), 'A5');
      expect(e.clear(`A1:A${2 * parts - 1}`)).toEqual({ ok: true });
      expect(e.writes()).not.toContain('A5');
      expect(e.land()).toEqual(hiddenRows(parts));
      expect(notice(e.viewer)).toBeNull();
    });
});

describe('a protected sheet with a locked empty cell between the values', () => {
  for (const parts of [4, 32, 33]) {
    const all = `A1:A${2 * parts - 1}`;
    const gap = () => guarded(parts, { gaps: [5] });

    test(`clears the values of ${parts} parts, and undo restores them`, async () => {
      const { viewer: v } = await mountConnected(viewers, gap());
      const before = heldBy(v);
      pick(v, all);
      expect(clearEnabled(v)).toBe(true);
      expect(v.clearValues()).toEqual({ ok: true });
      expect(heldBy(v)).toEqual(hiddenRows(parts));
      expect(v.undo()).toEqual({ ok: true });
      expect(heldBy(v)).toEqual(before);
      expect(v.snapshot().canUndo).toBe(false);
    });

    test(`the writer takes the clear of ${parts} parts`, async () => {
      const e = await connect(gap());
      expect(e.clear(all)).toEqual({ ok: true });
      expect(e.writes()).not.toContain('A5');
      expect(e.land()).toEqual(hiddenRows(parts));
    });

    test(`a clear of all and a cut keep their size rule at ${parts} parts`, async () => {
      const tooMany = { ok: false, refusal: { code: 'hidden-ranges' } };
      const { viewer: v } = await mountConnected(viewers, gap());
      pick(v, all);
      if (parts > 32) {
        expect(v.clearAll()).toMatchObject(tooMany);
        expect(v.cut()).toMatchObject(tooMany);
        return;
      }
      expect(v.clearAll()).toEqual({ ok: true });
      expect(heldBy(v)).toEqual(hiddenRows(parts));
      expect(v.undo()).toEqual({ ok: true });
      const cut = v.cut();
      if (!cut.ok) throw new Error(cut.refusal.code);
      v.setActiveSheet(1);
      expect(v.paste(cut.content)).toEqual({ ok: true });
      expect(heldBy(v)).toEqual(hiddenRows(parts));
    });

    test(`refuses ${parts} parts with a locked value, and sends nothing`, async () => {
      const locked = (r: number) => (r === 3 ? c('B3', 9) : '');
      const bytes = guarded(parts, { gaps: [5], more: locked });
      const wide = `A1:B${2 * parts - 1}`;
      const { viewer: v } = await mountConnected(viewers, bytes);
      const before = heldBy(v);
      pick(v, wide);
      expect(clearEnabled(v)).toBe(false);
      expect(lockedAt(v.clearValues())).toEqual(['locked', 'cell', 'clear']);
      expect(heldBy(v)).toEqual(before);
      const e = await connect(bytes);
      expect(lockedAt(e.clear(wide))).toEqual(['locked', 'cell', 'clear']);
      expect(e.viewer.snapshot().refusal).toMatchObject({ code: 'locked', lock: 'cell' });
      expect(e.waits()).toBe(0);
    });

    test(`a selected locked empty cell is refused beside ${parts} parts`, async () => {
      const { viewer: v } = await mountConnected(viewers, guarded(parts + 4, { gaps: [5] }));
      for (const ranges of [['A5'], [`A7:A${2 * parts + 5}`, 'A5']]) {
        pick(v, ...ranges);
        expect(v.snapshot().selectionContentLocked).toBe(true);
        expect(lockedAt(v.clearValues())).toEqual(['locked', 'cell', 'clear']);
      }
    });
  }

  test('a hidden locked value does not lock a clear beside a locked empty cell', async () => {
    const { viewer: v } = await mountConnected(viewers, guarded(4, { gaps: [5] }));
    // Row 4 is hidden and locked with a value, and row 5 is the only row that shows.
    pick(v, 'A4:A5');
    expect(v.snapshot().selectionContentLocked).toBe(false);
    expect(v.clearValues()).toEqual({ ok: true });
    expect(v.snapshot().canUndo).toBe(false);
    pick(v, 'A4:A7');
    expect(clearEnabled(v)).toBe(true);
    expect(v.clearValues()).toEqual({ ok: true });
    expect(heldBy(v)).toEqual({ A1: '1', A2: '2', A3: '3', A4: '4', A6: '6', A8: '8' });
  });

  test('a cut of a split range moves its values, and a cut of one locked empty cell is refused', async () => {
    const free = '<col min="3" max="3" width="9" style="1"/>';
    const { viewer: v } = await mountConnected(viewers, guarded(4, { gaps: [5], cols: free }));
    pick(v, 'A5');
    expect(lockedAt(v.cut())).toEqual(['locked', 'cell', 'cut']);
    pick(v, 'A1:A3');
    const cut = v.cut();
    if (!cut.ok) throw new Error(cut.refusal.code);
    pick(v, 'C1');
    expect(v.paste(cut.content)).toEqual({ ok: true });
    const kept = { A2: '2', A4: '4', A6: '6', A7: '7', A8: '8' };
    expect(heldBy(v)).toEqual({ ...kept, C1: '1', C3: '3' });
  });
});

describe('a protected sheet while a connected command waits', () => {
  for (const parts of [32, 33])
    for (const step of ['undo', 'redo'] as const)
      test(`a clear after a waiting ${step} leaves out the locked cells, in ${parts} parts`, async () => {
        const e = await connect(guarded(parts, { gaps: [7] }));
        const wide = `A1:B${2 * parts - 1}`;
        if (step === 'undo') expect(e.clear('A5:A5')).toEqual({ ok: true });
        else {
          e.type('A5', '70');
          e.viewer.undo();
        }
        e.land();
        expect(e.viewer[step]()).toEqual({ ok: true });
        expect(e.clear(wide)).toEqual({ ok: true });
        if (parts > 32) expect(e.writes()).toHaveLength(parts - 1);
        expect(e.land()).toEqual(hiddenRows(parts));
        expect(e.viewer.undo()).toEqual({ ok: true });
        expect(e.land().A5).toBe(step === 'undo' ? '5' : '70');
      });

  test('a waiting entry in an unlocked empty cell is cleared', async () => {
    const more = (r: number) => (r === 9 ? '<c r="B9" s="1"/>' : '');
    const e = await connect(guarded(33, { gaps: [5], more }));
    e.type('B9', '7');
    expect(e.clear('A1:B65')).toEqual({ ok: true });
    expect(e.writes()).toContain('B9');
    expect(e.writes()).not.toContain('B5');
    expect(e.land()).toEqual(hiddenRows(33));
  });

  test('an entry that the writer refuses for its lock does not stop the clear', async () => {
    for (const parts of [4, 33]) {
      const e = await connect(guarded(parts, { gaps: [5] }));
      e.viewer.enterValue('7', at('A5'));
      expect(e.clear(`A1:A${2 * parts - 1}`)).toEqual({ ok: true });
      if (e.waits() === 2) e.refuse();
      expect(e.land()).toEqual(hiddenRows(parts));
    }
  });

  test('the format of a row, a column, a cell, and a merged range decides what is named', async () => {
    const e = await connect(
      guarded(40, {
        gaps: [5, 7],
        // Column C is unlocked. Row 7 is unlocked, and row 9 is locked again. D11 is unlocked, and
        // C13 is locked. B2:B3 is a merged range that shows, and its unlocked cell is in row 2.
        cols: '<col min="3" max="3" width="9" style="1"/>',
        rowAttrs: (r) =>
          r === 7 ? 's="1" customFormat="1"' : r === 9 ? 's="0" customFormat="1"' : '',
        more: (r) =>
          ({ 2: '<c r="B2" s="1"/>', 11: '<c r="D11" s="1"/>', 13: '<c r="C13" s="0"/>' })[r] ?? '',
        merges: ['B2:B3'],
      })
    );
    e.clear('A1:A1');
    e.land();
    e.viewer.undo();
    expect(e.clear('A1:D79')).toEqual({ ok: true });
    const odd = Array.from({ length: 40 }, (_, i) => 2 * i + 1);
    const named = [
      ...odd.filter((r) => r !== 5).map((r) => `A${r}`),
      ...odd.filter((r) => r !== 9 && r !== 13).map((r) => `C${r}`),
      ...['B7', 'D7', 'D11', 'B2'],
    ];
    expect([...(e.writes() as string[])].sort()).toEqual(named.sort());
    expect(e.land()).toEqual(hiddenRows(40));
  });

  test('locked cells do not count toward the limit, and the state agrees', async () => {
    // Column A has 1,024 or 1,025 unlocked cells. The whole selection shows over 16 million.
    for (const [parts, ok] of [
      [1024, true],
      [1025, false],
    ] as const) {
      const e = await connect(guarded(parts));
      e.clear('A5:A5');
      e.land();
      e.viewer.undo();
      const r = e.clear(`A1:XFD${2 * parts - 1}`);
      expect(r.ok).toBe(ok);
      expect(e.viewer.snapshot().clearValuesRefusal === null).toBe(ok);
      expect(e.waits()).toBe(ok ? 2 : 1);
      if (ok) expect(e.land()).toEqual(hiddenRows(parts));
    }
  });

  test('a locked value is refused before the clear is sent, also while an undo waits', async () => {
    const e = await connect(guarded(33, { more: (r) => (r === 9 ? c('B9', 1) : '') }));
    e.clear('A5:A5');
    e.land();
    e.viewer.undo();
    expect(lockedAt(e.clear('A1:B65'))).toEqual(['locked', 'cell', 'clear']);
    expect(e.waits()).toBe(1);
    expect(e.land().B9).toBe('1');
  });
});

test('the reason of a clear past the limit names the wait for an undo', () => {
  for (const text of [
    englishText('disabledReason.clearSessionLimit'),
    englishText('editing.connectionRefused.command-too-large'),
  ])
    expect(text).toContain('If an undo or a redo still waits for confirmation');
});
