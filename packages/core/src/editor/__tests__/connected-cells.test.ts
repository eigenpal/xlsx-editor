// A paste or an entry of text that a cell holds already, while commands of a connected editor
// wait for their receipts (`connected-cells.ts`). A cell that no waiting command can change keeps
// its content as it is: the runs of a rich text (`CT_Rst`, ECMA-376 Part 1, 18.4.8), an error
// (`x:c/@t="e"`, `ST_CellType`, 18.18.11), the stored result of a formula (`x:v`, 18.3.1.96), and
// an array formula (`x:f/@t="array"`, 18.3.1.40). A cell that a waiting command changes takes the
// text, so no paste over a waiting edit is lost, also when an undo that waits does not run.

import { afterEach, describe, expect, test } from 'bun:test';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { ConnectedCells, MAX_ARRAY_TESTS } from '../connected-cells.ts';
import { GEN, ManualScheduler, opened, receipt } from '../connection/__tests__/harness.ts';
import type { ConnectionCommand } from '../connection/types.ts';
import { connectEditor, type ClientMessage, type XlsxEditorInstance } from '../index.ts';
import { cellKey, readXlsx, sheetIndex, workbookIndex, xmlPartOf } from '../../store/index.ts';
import type { Element } from '../../store/index.ts';
import { mountConnected } from './connected-mount.ts';
import { at } from './text-entry-book.ts';

const viewers: XlsxEditorInstance[] = [];
afterEach(() => {
  for (const v of viewers.splice(0)) v.destroy();
});

/** Invoices: a supplier in rich text (A2), an error (C2), a formula (B3), an array formula (D2). */
const invoices = () =>
  buildXlsx({
    sheets: [
      {
        name: 'S',
        rows:
          row(1, [c('A1', 'Supplier'), c('B1', 'Net'), c('C1', 'Status'), c('D1', 'Tax')]) +
          row(2, [
            '<c r="A2" t="inlineStr"><is><r><rPr><b/></rPr><t>Acme</t></r><r><t> Ltd</t></r></is></c>',
            c('B2', 5),
            '<c r="C2" t="e"><v>#N/A</v></c>',
            '<c r="D2"><f t="array" ref="D2:D3">B2:B3*2</f><v>10</v></c>',
          ]) +
          row(3, [
            '<c r="A3" t="b"><v>1</v></c>',
            '<c r="B3"><f>B2*2</f><v>10</v></c>',
            c('C3', 'ok'),
            c('D3', 20),
          ]),
      },
      { name: 'Other', rows: row(1, [c('A1', 1)]) },
    ],
  });

/** The block of A2:D3 as text, with the amount of B2 changed to 6. */
const BLOCK = 'Acme Ltd\t6\t#N/A\t=B2:B3*2\nTRUE\t=B2*2\tok\t20';

async function connect(bytes = invoices()) {
  const { viewer } = await mountConnected(viewers, bytes);
  const sent: ClientMessage[] = [];
  const r = connectEditor(viewer, {
    transport: { send: (m) => sent.push(m) },
    scheduler: new ManualScheduler(),
  });
  if (!r.ok) throw new Error(r.code);
  const { connection } = r;
  connection.receive(opened(1));
  const type = (ref: string, text: string) =>
    expect(viewer.enterValue(text, at(ref))).toEqual({ ok: true });
  const paste = (ref: string, text: string) => {
    viewer.select(at(ref));
    expect(viewer.paste({ text })).toEqual({ ok: true });
  };
  const step = (which: 'undo' | 'redo') => expect(viewer[which]()).toEqual({ ok: true });
  const waits = () => connection.state().pending.length;
  /** The cells that the last waiting command writes. */
  const writes = () => {
    const command = connection.state().pending.at(-1)?.command;
    return command?.kind === 'edit' ? command.ops.map((o) => o.ref) : (command?.kind ?? null);
  };
  /** The writer answers the command in flight. */
  const answer = (outcome: 'accepted' | 'no-op' | 'refused') => {
    const m = sent.filter((s) => s.kind === 'command').at(-1);
    if (m?.kind !== 'command') throw new Error('no command');
    const { requestId, baseRevision: revision } = m;
    if (outcome === 'refused')
      connection.receive({
        kind: 'refused',
        generation: GEN,
        requestId,
        code: 'store-refused',
        revision,
      });
    else connection.receive(receipt(requestId, revision, false, outcome));
  };
  const land = (count = waits()) => {
    for (let i = 0; i < count; i += 1) answer('accepted');
    expect(connection.state().mirror).toBe('in-step');
  };
  /** The elements of cells in the file that a save gives, after the session. */
  const saved = async (...refs: string[]) => {
    connection.disconnect();
    const file = await viewer.save();
    const read = readXlsx(file!);
    if (!read.ok) throw new Error('read');
    const index = workbookIndex(read.pkg)!;
    const { cells } = sheetIndex(xmlPartOf(read.pkg, index.sheets[0]!.partName)!);
    return refs.map((ref) => cells.get(cellKey(at(ref).row, at(ref).col))!.el);
  };
  const clear = (ref: string) => {
    viewer.select(at(ref));
    expect(viewer.clearValues()).toEqual({ ok: true });
  };
  const content = (ref: string) => {
    viewer.select(at(ref));
    return viewer.snapshot().activeCell?.content;
  };
  return {
    viewer,
    connection,
    type,
    paste,
    clear,
    step,
    waits,
    writes,
    answer,
    land,
    content,
    saved,
  };
}

const type = (el: Element) => el.attrs.find((a) => a.local === 't')?.value;
const inner = (el: Element, local: string): Element[] =>
  el.children.flatMap((k) =>
    k.type === 'element' ? [...(k.local === local ? [k] : []), ...inner(k, local)] : []
  );
const text = (el: Element | undefined) =>
  el?.children.map((k) => (k.type === 'text' ? k.value : '')).join('');

describe('a paste of the same block with one new amount', () => {
  const cases: [string, (e: Awaited<ReturnType<typeof connect>>) => void][] = [
    ['no command waits', () => {}],
    ['an edit of another cell waits', (e) => e.type('E9', 'x')],
    [
      'an edit beside the block and one between its rows and columns wait',
      (e) => {
        e.type('E2', 'x');
        e.type('A4', 'y');
        e.type('E9', 'z');
      },
    ],
    [
      'an edit, its undo, and its redo wait',
      (e) => {
        e.type('E9', 'x');
        e.step('undo');
        e.step('redo');
      },
    ],
    [
      'an edit of another cell and its undo wait',
      (e) => {
        e.type('E9', 'x');
        e.step('undo');
      },
    ],
    [
      'an undo of an applied edit of another cell waits',
      (e) => {
        e.type('E9', 'x');
        e.land();
        e.step('undo');
      },
    ],
  ];
  test.each(cases)('keeps the other cells while %s', async (_, wait) => {
    const e = await connect();
    wait(e);
    e.paste('A2', BLOCK);
    expect(e.writes()).toEqual(['B2']);
    e.land();
    expect(e.waits()).toBe(0);
    const [rich, amount, error, array, formula] = await e.saved('A2', 'B2', 'C2', 'D2', 'B3');
    expect(text(inner(amount!, 'v')[0])).toBe('6');
    expect([inner(rich!, 'r').length, inner(rich!, 'b').length]).toEqual([2, 1]);
    expect([type(error!), text(inner(error!, 'v')[0])]).toEqual(['e', '#N/A']);
    expect(text(inner(formula!, 'f')[0])).toBe('B2*2');
    expect(text(inner(formula!, 'v')[0])).toBe('10');
    expect(type(inner(array!, 'f')[0]!)).toBe('array');
  });

  test('sends exactly the cells that the waiting edits change', async () => {
    const e = await connect();
    e.type('C3', 'late');
    e.type('E9', 'x');
    e.paste('A2', BLOCK);
    expect(e.writes()).toEqual(['B2', 'C3']);
    e.land();
    const [error, status] = await e.saved('C2', 'C3');
    expect(type(error!)).toBe('e');
    expect(e.viewer.snapshot().revision).toBe(3);
    e.viewer.select(at('C3'));
    expect(e.viewer.snapshot().activeCell?.content).toBe('ok');
    expect(type(status!)).not.toBe('e');
  });

  test('sends also a cell whose edit and undo both wait, and keeps the others', async () => {
    const e = await connect();
    e.type('A2', 'draft');
    e.step('undo');
    e.paste('A2', BLOCK);
    expect(e.writes()).toEqual(['A2', 'B2']);
    e.land();
    expect(e.content('A2')).toBe('Acme Ltd');
    const [error, array, formula] = await e.saved('C2', 'D2', 'B3');
    expect(type(error!)).toBe('e');
    expect(type(inner(array!, 'f')[0]!)).toBe('array');
    expect(text(inner(formula!, 'v')[0])).toBe('10');
  });

  test('sends nothing for the same block when only another cell waits', async () => {
    const e = await connect();
    e.type('E9', 'x');
    e.paste('A2', BLOCK.replace('\t6\t', '\t5\t'));
    expect([e.waits(), e.writes()]).toEqual([1, ['E9']]);
  });
});

describe('an equal value over a cell that a waiting command changes', () => {
  /** What the cell B2 holds at the end. */
  const end = (e: Awaited<ReturnType<typeof connect>>) => {
    e.land();
    e.viewer.select(at('B2'));
    return e.viewer.snapshot().activeCell?.content;
  };

  test.each([
    ['a paste', (e: Awaited<ReturnType<typeof connect>>) => e.paste('B2', '5')],
    ['an entry', (e: Awaited<ReturnType<typeof connect>>) => e.type('B2', '5')],
  ])('%s restores the value over a waiting edit, a clear, and a step', async (_, restore) => {
    const edited = await connect();
    edited.type('B2', '6');
    restore(edited);
    expect(edited.writes()).toEqual(['B2']);
    expect(end(edited)).toBe('5');

    const cleared = await connect();
    cleared.viewer.select(at('A1'), at('C2'));
    expect(cleared.viewer.clearValues()).toEqual({ ok: true });
    restore(cleared);
    expect(cleared.waits()).toBe(2);
    expect(end(cleared)).toBe('5');

    // The mirror holds 5 again, and the redo that waits brings 6 back.
    const redone = await connect();
    redone.type('B2', '6');
    redone.land();
    redone.step('undo');
    redone.land();
    redone.step('redo');
    restore(redone);
    expect(redone.waits()).toBe(2);
    expect(end(redone)).toBe('5');

    // The mirror holds 5 from an entry, and the undo that waits brings 7 back.
    const undone = await connect();
    undone.type('B2', '7');
    undone.type('B2', '5');
    undone.land();
    undone.step('undo');
    restore(undone);
    expect(undone.waits()).toBe(2);
    expect(end(undone)).toBe('5');
  });

  test('an entry of the same text in a rich text cell writes nothing for another edit', async () => {
    const e = await connect();
    e.type('E9', 'x');
    e.type('A2', 'Acme Ltd');
    expect([e.waits(), e.writes()]).toEqual([1, ['E9']]);
  });

  test('a waiting edit of another sheet does not count', async () => {
    const e = await connect();
    e.viewer.setActiveSheet(1);
    e.type('A2', 'x');
    e.viewer.setActiveSheet(0);
    e.paste('A2', BLOCK);
    expect(e.writes()).toEqual(['B2']);
  });
});

describe('a correction after an undo that does not run', () => {
  type Editor = Awaited<ReturnType<typeof connect>>;
  const amounts = () =>
    buildXlsx({
      sheets: [
        { name: 'S', rows: [2, 3, 4, 5].map((n) => row(n, [c(`B${n}`, n * 100)])).join('') },
      ],
    });
  const shown = (e: Editor) => ['B2', 'B3', 'B4', 'B5'].map(e.content);
  const held = (e: Editor) =>
    e.connection.state().unconfirmed.map((u) => [u.command.kind, u.reason]);
  /** A wrong block, its undo, and the right block, with one new amount. */
  const correct = (e: Editor) => {
    e.paste('B2', '9001\n9002\n9003\n9004');
    e.step('undo');
    e.paste('B2', '200\n300\n450\n500');
    expect(e.writes()).toEqual(['B2', 'B3', 'B4', 'B5']);
  };
  const RIGHT = ['200', '300', '450', '500'];
  const HELD = ['undo', 'history-base-changed'];

  test('a clear of an empty cell comes first and changes nothing', async () => {
    const e = await connect(amounts());
    e.clear('E9');
    correct(e);
    e.answer('no-op');
    expect(held(e)).toEqual([HELD]);
    e.land();
    expect(shown(e)).toEqual(RIGHT);
  });

  test('the writer refuses an earlier command', async () => {
    const e = await connect(amounts());
    e.type('E9', 'x');
    correct(e);
    e.answer('refused');
    expect(held(e)).toEqual([['edit', 'store-refused'], HELD]);
    e.land();
    expect(shown(e)).toEqual(RIGHT);
  });

  test('the user cancels an earlier command, or the undo', async () => {
    for (const kind of ['edit', 'undo'] as const) {
      const e = await connect(amounts());
      e.type('E9', 'x');
      e.type('E8', 'y');
      correct(e);
      const { pending } = e.connection.state();
      const input = kind === 'edit' ? pending[1]! : pending.find((p) => p.command.kind === kind)!;
      expect(e.connection.cancel(input.inputId)).toBe(true);
      expect(held(e)).toEqual(kind === 'edit' ? [HELD] : []);
      e.land();
      expect(shown(e)).toEqual(RIGHT);
    }
  });

  test('the user cancels an earlier command in flight, and the writer refuses it', async () => {
    const e = await connect(amounts());
    e.type('E9', 'x');
    expect(e.connection.cancel(e.connection.state().pending[0]!.inputId)).toBe(false);
    correct(e);
    e.answer('refused');
    e.land();
    expect(shown(e)).toEqual(RIGHT);
  });

  test('the commands wait offline', async () => {
    const e = await connect(amounts());
    e.connection.channelDown();
    e.clear('E9');
    correct(e);
    expect(e.waits()).toBe(4);
    e.connection.channelUp();
    e.connection.receive(opened(1));
    e.answer('no-op');
    e.land();
    expect(shown(e)).toEqual(RIGHT);
  });

  test('a typed value, and an undo that runs', async () => {
    for (const first of ['no-op', 'accepted'] as const) {
      const e = await connect(amounts());
      if (first === 'no-op') e.clear('E9');
      else e.type('E9', 'x');
      e.type('B2', '6');
      e.step('undo');
      e.type('B2', '200');
      expect(e.writes()).toEqual(['B2']);
      e.answer(first);
      // The edit of B2, then its undo if it still waits. After the undo, 200 changes nothing.
      e.land(e.waits() - 1);
      e.answer(first === 'no-op' ? 'accepted' : 'no-op');
      expect(e.connection.state().mirror).toBe('in-step');
      expect(shown(e)).toEqual(['200', '300', '400', '500']);
    }
  });

  test('a redo that does not run', async () => {
    const e = await connect(amounts());
    e.type('B2', '6');
    e.land();
    // B2 holds 6. The undo and the redo wait, and the user cancels the redo.
    e.step('undo');
    e.step('redo');
    e.type('B2', '6');
    expect(e.writes()).toEqual(['B2']);
    e.connection.cancel(e.connection.state().pending[1]!.inputId);
    e.land();
    expect(e.content('B2')).toBe('6');
  });
});

describe('an equal text in an array formula range', () => {
  type Editor = Awaited<ReturnType<typeof connect>>;
  const wrong: [string, (e: Editor) => void][] = [
    [
      'a clear of the block and its undo wait',
      (e) => {
        e.viewer.select(at('A2'), at('D3'));
        expect(e.viewer.clearValues()).toEqual({ ok: true });
        e.step('undo');
      },
    ],
    ['a wrong paste over the block waits', (e) => e.paste('A2', 'Bad\t9\tq\tz\ny\t1\tn\t3')],
  ];
  // The writer refuses each command that meets the array range D2:D3, as the store does.
  test.each(wrong)('is not sent while %s, so the right paste applies', async (_, wait) => {
    const e = await connect();
    wait(e);
    e.paste('A2', BLOCK);
    expect(e.writes()).toEqual(['A2', 'B2', 'C2', 'A3', 'B3', 'C3']);
    e.answer('refused');
    e.land();
    expect(['A2', 'B2', 'C3', 'D3'].map(e.content)).toEqual(['Acme Ltd', '6', 'ok', '20']);
    const [array] = await e.saved('D2');
    expect(type(inner(array!, 'f')[0]!)).toBe('array');
  });

  test('sends no typed text, and still sends another one', async () => {
    const e = await connect();
    e.viewer.select(at('A2'), at('D3'));
    expect(e.viewer.clearValues()).toEqual({ ok: true });
    e.type('D2', '=B2:B3*2');
    e.type('D3', '20');
    expect(e.waits()).toBe(1);
    e.type('D3', '21');
    expect([e.waits(), e.writes()]).toEqual([2, ['D3']]);
  });

  test('is sent past the bound of the range tests', () => {
    // Each cell of row 2 is an array formula of its own.
    const count = 4096;
    const letters = (n: number): string =>
      n < 0 ? '' : letters(Math.floor(n / 26) - 1) + String.fromCharCode(65 + (n % 26));
    const refs = Array.from({ length: count }, (_, i) => `${letters(i)}2`);
    const array = (ref: string) => `<c r="${ref}"><f t="array" ref="${ref}">1</f><v>1</v></c>`;
    const read = readXlsx(buildXlsx({ sheets: [{ name: 'S', rows: row(2, refs.map(array)) }] }));
    if (!read.ok) throw new Error('read');
    const part = xmlPartOf(read.pkg, workbookIndex(read.pkg)!.sheets[0]!.partName)!;
    const all: ConnectionCommand = {
      kind: 'edit',
      ops: [{ op: 'clearValues', sheet: 'S', ref: 'A1:XFD9' }],
      selectionBefore: null,
      selectionAfter: null,
    };
    const changes = new ConnectedCells().changes([all], 'S', part)!;
    expect([changes(0, 0), changes(1, 0), changes(1, count - 1)]).toEqual([true, false, false]);
    for (let i = 3; i < MAX_ARRAY_TESTS / count; i += 1) changes(1, 0);
    expect(changes(1, 0)).toBe(true);
  });
});

describe('ConnectedCells', () => {
  const edit = (...refs: string[]): ConnectionCommand => ({
    kind: 'edit',
    ops: refs.map((ref) => ({ op: 'clearValues', sheet: 'S', ref })),
    selectionBefore: null,
    selectionAfter: null,
  });
  const undo: ConnectionCommand = { kind: 'undo' };
  const hit = (
    cells: ConnectedCells,
    waiting: readonly ConnectionCommand[],
    refs: readonly string[]
  ) => {
    const changes = cells.changes(waiting, 'S');
    return refs.filter((ref) => changes?.(at(ref).row, at(ref).col));
  };

  test('reads a range by its edges, and an unknown reference as the whole sheet', () => {
    const cells = new ConnectedCells();
    const around = ['A2', 'B1', 'B2', 'C3', 'D3', 'C4'];
    expect(hit(cells, [edit('B2:C3')], around)).toEqual(['B2', 'C3']);
    expect(hit(cells, [edit('B:C')], around)).toEqual(around);
    expect(hit(cells, [], around)).toEqual([]);
  });

  test('counts each step that a command moves, also when a later one moves it back', () => {
    const cells = new ConnectedCells();
    const refs = ['A1', 'B1', 'C1'];
    cells.applied(edit('A1'), { undo: 1, redo: 0 });
    expect(hit(cells, [edit('B1'), undo], refs)).toEqual(['B1']);
    expect(hit(cells, [edit('B1'), undo, undo], refs)).toEqual(['A1', 'B1']);
    expect(hit(cells, [undo, { kind: 'redo' }], refs)).toEqual(['A1']);
    // A projection leaves the history as it is, and a step that is not there moves nothing.
    expect(hit(cells, [{ kind: 'redo' }], refs)).toEqual([]);
  });

  test('drops the steps that the history of the store dropped', () => {
    const cells = new ConnectedCells();
    cells.applied(edit('A1'), { undo: 1, redo: 0 });
    cells.applied(edit('B1'), { undo: 1, redo: 0 });
    expect(hit(cells, [undo, undo], ['A1', 'B1'])).toEqual(['B1']);
    cells.applied(undo, { undo: 0, redo: 1 });
    expect(hit(cells, [{ kind: 'redo' }], ['A1', 'B1'])).toEqual(['B1']);
  });
});
