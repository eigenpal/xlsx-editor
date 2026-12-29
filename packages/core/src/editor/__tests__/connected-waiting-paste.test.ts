// A paste of the confirmed value of a cell, in a connected editor, while an earlier command that
// changes the cell waits: the paste is the later input, so its value is the last value. The writer
// is a store of its own that applies each command in order, so a case also checks that both
// copies agree, and that an unconnected editor gives the same cells for the same steps.

import { afterEach, describe, expect, test } from 'bun:test';
import type { NumberLocale } from '../../cascade/index.ts';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import {
  attr,
  cellKey,
  parseCellRef,
  sheetIndex,
  workbookIndex,
  WorkbookDocumentStore,
  xmlPartOf,
} from '../../store/index.ts';
import { readPackage } from './incremental-reads-helpers.ts';
import { cellContent } from '../cell-content.ts';
import { MAX_COMMAND_BYTES, MAX_PENDING_INPUTS } from '../connection/inputs.ts';
import { GEN, ManualScheduler, opened, receipt } from '../connection/__tests__/harness.ts';
import type { ClientMessage, CommandMessage } from '../connection/types.ts';
import { connectEditor, type EditorConnectionOptions, type XlsxEditorInstance } from '../index.ts';
import { editingOf } from '../editing-registry.ts';
import { mountConnected } from './connected-mount.ts';

const editors: XlsxEditorInstance[] = [];
afterEach(() => {
  for (const editor of editors.splice(0)) editor.destroy();
});

const RICH = '<si><r><rPr><b/></rPr><t>Bold</t></r><r><t> plain</t></r></si>';
/** A1 is 2, B1 is a formula, C1 is empty, D1 is rich text and E1 an error value. */
const ITEMS = buildXlsx({
  sheets: [
    {
      name: 'Items',
      rows: row(1, [
        c('A1', 2),
        c('B1', 10, { f: 'A1*5' }),
        c('D1', 0, { t: 's' }),
        c('E1', '#N/A', { t: 'e' }),
      ]),
    },
  ],
  rawStrings: [RICH],
});
/** A protected sheet: A1 is locked, and B1 and C1 are not (`x:protection/@locked`, 18.8.33). */
const LOCKED = buildXlsx({
  sheets: [
    {
      name: 'Items',
      rows: row(1, [c('A1', 2), c('B1', 3, { s: 1 }), c('C1', 5, { s: 1 })]),
      beforeMerges: '<sheetProtection sheet="1"/>',
    },
  ],
  styles: {
    cellXfs: [
      '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyProtection="1"><protection locked="0"/></xf>',
    ],
  },
});

const at = (ref: string) => {
  const { row: r, col } = parseCellRef(ref)!;
  return { row: r, col };
};
const readCell = (store: WorkbookDocumentStore, ref: string, locale: NumberLocale) => {
  const { package: pkg } = store;
  const index = workbookIndex(pkg)!;
  return cellContent(pkg, index, index.sheets[0]!.partName, at(ref), locale);
};

/** The steps that a user takes, on any editor. */
function steps(viewer: XlsxEditorInstance) {
  return {
    enter: (ref: string, value: string) =>
      expect(viewer.enterValue(value, at(ref))).toEqual({ ok: true }),
    paste: (ref: string, text: string) => {
      viewer.select(at(ref));
      return viewer.paste({ text });
    },
    clear: (from: string, to = from) => {
      viewer.select(at(from), at(to));
      expect(viewer.clearValues()).toEqual({ ok: true });
    },
    cells: (...refs: string[]) =>
      refs.map((ref) => {
        viewer.select(at(ref));
        return viewer.snapshot().activeCell?.content;
      }),
  };
}

async function connected(bytes = ITEMS, options: Partial<EditorConnectionOptions> = {}) {
  const { viewer } = await mountConnected(editors, bytes);
  const writer = new WorkbookDocumentStore(readPackage(bytes));
  const sent: ClientMessage[] = [];
  const r = connectEditor(viewer, {
    transport: { send: (m) => sent.push(m) },
    scheduler: new ManualScheduler(),
    ...options,
  });
  if (!r.ok) throw new Error(r.code);
  const conn = r.connection;
  conn.receive(opened(1));
  const commands = () => sent.filter((m): m is CommandMessage => m.kind === 'command');
  /** The writer answers the command in flight, or refuses it. */
  const answer = (refuse = false) => {
    const m = commands().at(-1)!;
    const from = writer.revision;
    const { command } = m;
    const done =
      !refuse &&
      (command.kind === 'edit' ? writer.transact(command.ops) : writer[command.kind]()).ok;
    if (done)
      return conn.receive(
        receipt(m.requestId, m.baseRevision, false, writer.revision > from ? 'accepted' : 'no-op')
      );
    conn.receive({
      kind: 'refused',
      generation: GEN,
      requestId: m.requestId,
      code: 'store-refused',
      revision: m.baseRevision,
    });
  };
  /** The writer answers every waiting command. */
  const settle = () => {
    for (let i = 0; conn.state().pending.length > 0 && i < MAX_PENDING_INPUTS; i += 1) answer();
    expect(conn.state().pending).toEqual([]);
    expect(conn.state().mirror).toBe('in-step');
  };
  /** The cells that the newest input names, sent or not. */
  const named = () => {
    const last = conn.state().pending.at(-1)?.command;
    return last?.kind === 'edit' ? last.ops.map((o) => o.ref) : last?.kind;
  };
  const refused = () => {
    const o = viewer.snapshot().editOutcomes?.refused;
    return o ? [o.first?.ref, o.cells] : null;
  };
  const both = (...refs: string[]) => {
    const shown = steps(viewer).cells(...refs);
    const { numberLocale } = viewer.snapshot();
    expect(refs.map((ref) => readCell(writer, ref, numberLocale))).toEqual(shown as string[]);
    return shown;
  };
  return { viewer, conn, writer, answer, settle, named, refused, both, ...steps(viewer) };
}

/** The same steps on an editor with no session: each applies at once. */
async function alone() {
  const { viewer } = await mountConnected(editors, ITEMS);
  return { viewer, ...steps(viewer) };
}

const OK = { ok: true } as const;

describe('a paste of the confirmed value while an earlier change of the cell waits', () => {
  test('is the last value, alone and beside other cells', async () => {
    const h = await connected();
    h.enter('A1', '4');
    expect(h.paste('A1', '2')).toEqual(OK);
    expect(h.named()).toEqual(['A1']);
    h.settle();
    expect(h.both('A1')).toEqual(['2']);

    h.enter('A1', '4');
    // B1 and D1 keep their content, and no waiting command names them: the paste leaves them out.
    expect(h.paste('A1', '2\t=A1*5\t9\tBold plain')).toEqual(OK);
    expect(h.named()).toEqual(['A1', 'C1']);
    h.settle();
    expect(h.both('A1', 'B1', 'C1')).toEqual(['2', '=A1*5', '9']);
  });

  test('undoes and redoes as in an unconnected editor', async () => {
    const [h, own] = [await connected(), await alone()];
    for (const e of [h, own]) {
      e.enter('A1', '4');
      expect(e.paste('A1', '2')).toEqual(OK);
    }
    h.settle();
    for (const [step, value] of [
      ['undo', '4'],
      ['undo', '2'],
      ['redo', '4'],
      ['redo', '2'],
    ] as const) {
      expect(h.viewer[step]()).toEqual(own.viewer[step]());
      h.settle();
      expect(h.both('A1')).toEqual([value]);
      expect(own.cells('A1')).toEqual([value]);
    }
    expect(h.viewer.snapshot()).toMatchObject({ canUndo: true, canRedo: false });
    expect(own.viewer.snapshot()).toMatchObject({ canUndo: true, canRedo: false });
  });

  test('restores a cell that a waiting clear empties, a formula too', async () => {
    const h = await connected();
    h.clear('A1', 'C1');
    expect(h.paste('A1', '2\t=A1*5')).toEqual(OK);
    expect(h.named()).toEqual(['A1', 'B1']);
    h.settle();
    expect(h.both('A1', 'B1', 'C1')).toEqual(['2', '=A1*5', '']);
  });

  test('empties a blank cell that a waiting edit fills, and no cell that has no text', async () => {
    const h = await connected();
    expect(h.paste('A2', '1\t2\t3\n4\t5\t6')).toEqual(OK);
    // The second line has one cell: B3 and C3 get no text, so the waiting paste fills them.
    expect(h.paste('A2', '\t2\t\n7')).toEqual(OK);
    expect(h.named()).toEqual(['A2', 'B2', 'C2', 'A3']);
    h.settle();
    expect(h.both('A2', 'B2', 'C2', 'A3', 'B3', 'C3')).toEqual(['', '2', '', '7', '5', '6']);
  });

  test('counts every waiting edit, also one that waits offline', async () => {
    const h = await connected();
    h.conn.channelDown();
    h.enter('A1', '4');
    h.enter('C1', '8');
    expect(h.paste('A1', '2')).toEqual(OK);
    expect(h.named()).toEqual(['A1']);
    h.conn.channelUp();
    h.conn.receive(opened(1));
    h.settle();
    expect(h.both('A1', 'C1')).toEqual(['2', '8']);
  });
});

describe('a paste of the confirmed value while an undo or a redo waits', () => {
  test('is the last value of a cell that the step changes', async () => {
    const h = await connected();
    h.enter('A1', '4');
    h.settle();
    h.viewer.undo();
    expect(h.paste('A1', '4\t=A1*5')).toEqual(OK);
    expect(h.named()).toEqual(['A1']);
    h.settle();
    expect(h.both('A1')).toEqual(['4']);

    h.viewer.undo();
    h.settle();
    expect(h.both('A1')).toEqual(['2']);
    h.viewer.redo();
    expect(h.paste('A1', '2')).toEqual(OK);
    h.settle();
    expect(h.both('A1')).toEqual(['2']);
  });

  test('sends nothing for a cell that no step can change, so rich text and errors stay', async () => {
    const h = await connected();
    h.enter('A1', '4');
    h.settle();
    h.viewer.undo();
    const before = h.conn.state().pending.length;
    expect(h.paste('D1', 'Bold plain\t#N/A')).toEqual(OK);
    expect(h.conn.state().pending).toHaveLength(before);
    h.settle();
    expect(h.both('A1', 'D1', 'E1')).toEqual(['2', 'Bold plain', '#N/A']);
    // The cells keep `x:c/@t` of a shared string and of an error (`ST_CellType`, 18.18.11).
    const { pkg, entry } = editingOf(h.viewer)!.target!;
    const { cells } = sheetIndex(xmlPartOf(pkg, entry.partName)!);
    expect([3, 4].map((col) => attr(cells.get(cellKey(0, col))!.el, 't'))).toEqual(['s', 'e']);
  });

  test('forgets the edits that a later edit dropped from the history', async () => {
    const h = await connected();
    h.enter('A1', '4');
    h.settle();
    h.viewer.undo();
    h.settle();
    // This edit drops the redo of A1, so no later step can change A1.
    h.enter('C1', '8');
    h.settle();
    h.viewer.undo();
    expect(h.paste('A1', '2')).toEqual(OK);
    expect(h.named()).toBe('undo');
    expect(h.paste('C1', '8')).toEqual(OK);
    expect(h.named()).toEqual(['C1']);
    h.settle();
    expect(h.both('A1', 'C1')).toEqual(['2', '8']);
  });
});

describe('a paste that has nothing to send', () => {
  test('sends nothing when no command waits, or when none names the cell', async () => {
    const h = await connected();
    expect(h.paste('A1', '2')).toEqual(OK);
    expect(h.conn.state().pending).toEqual([]);
    h.enter('C1', '8');
    expect(h.paste('A1', '2')).toEqual(OK);
    expect(h.conn.state().pending).toHaveLength(1);
    h.settle();
    expect(h.viewer.undo()).toEqual(OK);
    h.settle();
    expect(h.both('A1', 'C1')).toEqual(['2', '']);
    expect(h.viewer.snapshot().canUndo).toBe(false);
  });

  test('and a typed value follow one rule', async () => {
    const h = await connected();
    h.enter('C1', '8');
    h.enter('A1', '2');
    expect(h.named()).toEqual(['C1']);
    h.enter('A1', '4');
    h.enter('A1', '2');
    expect(h.conn.state().pending).toHaveLength(3);
    h.settle();
    expect(h.both('A1', 'C1')).toEqual(['2', '8']);
  });

  test('adds no undo step when the waiting edit is refused', async () => {
    const h = await connected();
    h.enter('A1', '4');
    expect(h.paste('A1', '2')).toEqual(OK);
    h.answer(true);
    expect(h.refused()).toEqual(['A1', 1]);
    h.settle();
    expect(h.both('A1')).toEqual(['2']);
    expect(h.refused()).toBeNull();
    expect(h.viewer.snapshot().canUndo).toBe(false);
  });

  test('leaves out a locked cell, whose waiting edit the writer refuses', async () => {
    const h = await connected(LOCKED);
    expect(h.paste('A1', '7\t8\t9')).toEqual(OK);
    expect(h.paste('A1', '2\t3\t9')).toEqual(OK);
    expect(h.named()).toEqual(['B1', 'C1']);
    h.settle();
    expect(h.both('A1', 'B1', 'C1')).toEqual(['2', '3', '9']);
    // The refused paste gave 7 to A1: that value is still missing.
    expect(h.refused()).toEqual(['A1', 1]);
  });
});

describe('the notice of refused edits', () => {
  test('names the pasted cell when the earlier edit lands and the paste does not', async () => {
    const h = await connected();
    h.enter('A1', '4');
    expect(h.paste('A1', '2\t\t9')).toEqual(OK);
    h.answer();
    h.answer(true);
    expect(h.both('A1', 'C1')).toEqual(['4', '']);
    expect(h.refused()).toEqual(['A1', 3]);
  });

  test('drops a cell that keeps its value while an edit of another cell waits', async () => {
    const h = await connected();
    h.enter('A1', '4');
    h.answer(true);
    h.enter('C1', '8');
    expect(h.paste('A1', '2')).toEqual(OK);
    expect(h.refused()).toBeNull();
    h.settle();
    expect(h.both('A1', 'C1')).toEqual(['2', '8']);
  });

  test('keeps the cell when the editor refuses the paste, and sends nothing', async () => {
    let large = false;
    const sizeOf = () => (large ? MAX_COMMAND_BYTES + 1 : 1);
    const h = await connected(ITEMS, { sizeOf });
    h.enter('A1', '4');
    h.answer(true);
    large = true;
    expect(h.paste('A1', '2\t\t9')).toMatchObject({
      ok: false,
      refusal: { detail: 'command-too-large' },
    });
    expect(h.conn.state().pending).toEqual([]);
    expect(h.refused()).toEqual(['A1', 1]);
  });
});
