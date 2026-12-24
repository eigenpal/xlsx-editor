// A value typed in a cell whose content no edit can keep or replace is refused before a cell editor
// opens: a cell of an array or data table range, a shared formula master whose child cannot take
// its own formula (`x:f/@t`, `@ref`, and `@si`, `CT_CellFormula`, ECMA-376 Part 1, 18.3.1.40), and a
// cell with other markup compatibility content (ECMA-376 Part 3, 7.5). Enter and Tab then stay, so
// the next value replaces no payment beside it. With no typed text, the keys move as before. The
// standard states no keys, so the rules are rules of the editor. Each case reads the saved sheet.

import { afterEach, describe, expect, test } from 'bun:test';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import type { XlsxEditorInstance } from '../index.ts';
import { editingOf } from '../editing-registry.ts';
import { heldEntry } from '../held-entry.ts';
import { parseCellRef, readXlsx, xmlPartOf } from '../../store/index.ts';
import { serializeXmlPart } from '../../store/package-write/serialize.ts';
import { flushEditor } from './flush-editor.ts';
import { mountConnected } from './connected-mount.ts';

let viewers: XlsxEditorInstance[] = [];
afterEach(() => {
  for (const v of viewers) v.destroy();
  viewers = [];
});

const wrap = (xml: string) =>
  '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" ' +
  `xmlns:e="urn:example:extension"><mc:Choice Requires="e">${xml}</mc:Choice></mc:AlternateContent>`;
const cell = (ref: string, xml: string) => `<c r="${ref}">${xml}</c>`;

/** Payments in A1:D4, with other content in the cells that `given` names. */
const sheet = (given: Readonly<Record<string, string>>) =>
  buildXlsx({
    sheets: [
      {
        name: 'S',
        rows: [1, 2, 3, 4]
          .map((r) =>
            row(
              r,
              ['A', 'B', 'C', 'D'].map((col, i) => {
                const ref = `${col}${r}`;
                return given[ref] === undefined ? c(ref, r * 10 + i) : cell(ref, given[ref]);
              })
            )
          )
          .join(''),
      },
    ],
  });
const TABLE = '<f t="dataTable" ref="B2:B3" dt2D="0" dtr="0" r1="A1"/><v>5</v>';
const ALONE = '<f t="array" ref="B2">SUM(A1:A2)</f><v>30</v>';
/** Each cell that refuses typed text, with the code and the subject of the refusal. */
const CASES = [
  ['an array formula', 'B2', { B2: ALONE }, 'shared-formula', 'S!B2'],
  [
    'a cell of an array range with no formula of its own',
    'B3',
    { B2: '<f t="array" ref="B2:B3">A2:A3</f><v>20</v>', B3: '<v>30</v>' },
    'shared-formula',
    'S!B2:B3',
  ],
  ['a data table range', 'B3', { B2: TABLE, B3: '<v>6</v>' }, 'shared-formula', 'S!B2:B3'],
  [
    'a shared formula master that cannot unshare',
    'B2',
    {
      B2: '<f t="shared" ref="B2:B3" si="0">A2*2</f><v>40</v>',
      B3: wrap('<f t="shared" si="0"/><v>60</v>'),
    },
    'shared-formula',
    'S!B2:B3',
  ],
  [
    'a cell with alternate content',
    'B2',
    { B2: `<v>5</v>${wrap('<e:x>keep</e:x>')}` },
    'cell-alternate-content',
    'S!B2',
  ],
] as const;

const BACK = { shiftKey: true };
const KEYS = [
  ['Enter', {}, 'down'],
  ['Enter', BACK, 'up'],
  ['Tab', {}, 'right'],
  ['Tab', BACK, 'left'],
] as const;
const beside = (ref: string, move: 'down' | 'up' | 'right' | 'left') => {
  const [col, r] = [ref.charCodeAt(0), Number(ref[1])];
  const [dc, dr] = { down: [0, 1], up: [0, -1], right: [1, 0], left: [-1, 0] }[move] as [
    number,
    number,
  ];
  return `${String.fromCharCode(col + dc)}${r + dr}`;
};

async function open(bytes: Uint8Array, at: string) {
  const { viewer: v, win, input, scroller } = await mountConnected(viewers, bytes);
  const W = win as unknown as typeof globalThis;
  const s = {
    v,
    /** Press a key where the keyboard is. False when the editor took it. */
    key(k: string, init: KeyboardEventInit = {}) {
      const el = v.snapshot().editing ? input : scroller;
      const e = new W.KeyboardEvent('keydown', {
        key: k,
        bubbles: true,
        cancelable: true,
        ...init,
      });
      const left = el.dispatchEvent(e);
      flushEditor(v);
      return left;
    },
    keys: (...all: string[]) => all.forEach((k) => s.key(k)),
    go: (ref: string) => expect(v.selectReference(ref).ok).toBe(true),
    active: () => v.snapshot().activeCell?.ref,
    live: () => scroller.ownerDocument.querySelector('[aria-live]')?.textContent,
    /** The worksheet part in the saved workbook. */
    saved() {
      const r = readXlsx(v.save()!);
      if (!r.ok) throw new Error('the saved file did not open');
      return serializeXmlPart(xmlPartOf(r.pkg, '/xl/worksheets/sheet1.xml')!);
    },
  };
  s.go(at);
  return s;
}

for (const [name, at, given, code, subject] of CASES)
  describe(name, () => {
    const REFUSED = { code, subject };

    test('two typed values with each key replace no payment, also after a save', async () => {
      const s = await open(sheet(given), at);
      const before = s.saved();
      for (const [k, init] of KEYS) {
        s.go(at);
        for (const digit of ['7', '8']) {
          s.key(digit);
          expect(s.v.save()).not.toBeNull();
          for (const repeat of [false, true]) {
            // The editor takes the key: Tab moves the focus to no other control.
            expect([k, s.key(k, { ...init, repeat })]).toEqual([k, false]);
            const { refusal, editing } = s.v.snapshot();
            expect([s.active(), editing, refusal]).toMatchObject([at, false, REFUSED]);
          }
        }
      }
      expect(s.v.snapshot().canUndo).toBe(false);
      expect(s.saved()).toBe(before);
    });

    test('the formula bar holds each move too', async () => {
      const s = await open(sheet(given), at);
      const before = s.saved();
      for (const [, , move] of KEYS)
        for (const text of ['7', '8']) {
          const refused = { ok: false, refusal: REFUSED } as const;
          expect(s.v.setEditText(text)).toMatchObject(refused);
          expect(s.v.commitEdit(move)).toMatchObject(refused);
          expect(s.active()).toBe(at);
        }
      expect(s.saved()).toBe(before);
    });

    test('with no typed text, each key moves, also after F2, a clear, or a write from code', async () => {
      const s = await open(sheet(given), at);
      const before = s.saved();
      for (const first of [
        () => {},
        () => s.key('F2'),
        () => s.key('Delete'),
        () => void s.v.beginEdit(),
        () => void s.v.enterValue('7'),
      ])
        for (const [k, init, move] of KEYS) {
          s.go(at);
          first();
          s.key(k, init);
          expect([k, s.active(), s.v.snapshot().refusal]).toEqual([k, beside(at, move), null]);
        }
      expect(s.saved()).toBe(before);
    });

    test('a move that the user chooses goes on, and the next value lands with one undo step', async () => {
      type S = Awaited<ReturnType<typeof open>>;
      const goes = [
        ['an arrow', (s: S) => s.key('ArrowRight'), beside(at, 'right')],
        ['a reference', (s: S) => s.go('D4'), 'D4'],
        ['a selection', (s: S) => s.v.select(parseCellRef('A4')!), 'A4'],
        [
          'a dismissal and Tab',
          (s: S) => (s.v.dismissRefusal(), s.key('Tab')),
          beside(at, 'right'),
        ],
      ] as const;
      for (const [label, go, lands] of goes) {
        const s = await open(sheet(given), at);
        const before = s.saved();
        s.keys('7', 'Enter');
        go(s);
        expect([label, s.active(), s.v.snapshot().refusal]).toEqual([label, lands, null]);
        s.keys('9', 'Enter');
        expect(s.saved()).toContain(`<c r="${lands}"><v>9</v></c>`);
        expect(s.v.undo().ok).toBe(true);
        expect([label, s.v.snapshot().canUndo, s.saved()]).toEqual([label, false, before]);
      }
    });

    test('each key that ends an entry says the reason again, and Escape then Tab leaves', async () => {
      const s = await open(sheet(given), at);
      const heard: string[] = [];
      let last = s.live();
      for (const [k, repeat] of [['7'], ['Enter'], ['Enter', true], ['8'], ['Tab']] as const) {
        s.key(k, { repeat: repeat === true });
        if (s.live() !== last) heard.push(k);
        last = s.live();
        expect(last).toContain('Edit another cell');
      }
      expect(heard).toEqual(['7', 'Enter', '8', 'Tab']);
      // F2 opens no editor and ends no hold.
      s.keys('F2', 'Enter');
      expect(s.active()).toBe(at);
      s.key('Escape');
      expect(s.active()).toBe(at);
      // The browser takes the key: the grid is no keyboard trap (WCAG 2.1.2).
      expect(s.key('Tab')).toBe(true);
    });
  });

describe('a cell that takes typed text', () => {
  test('a shared formula master that unshares its child commits, and the keys move', async () => {
    const s = await open(
      sheet({
        B2: '<f t="shared" ref="B2:B3" si="0">A2*2</f><v>40</v>',
        B3: '<f t="shared" si="0"/><v>60</v>',
      }),
      'B2'
    );
    s.keys('7', 'Tab', '8', 'Enter');
    const saved = s.saved();
    expect(saved).toContain('<c r="B2"><v>7</v></c><c r="C2"><v>8</v></c>');
    expect(saved).toContain('<f>A3*2</f>');
  });

  test('a cell beside the range commits and moves past it with no text', async () => {
    const s = await open(sheet({ B2: ALONE }), 'B1');
    s.keys('7', 'Enter', 'Enter', '8', 'Enter');
    const saved = s.saved();
    expect(saved).toContain('<c r="B1"><v>7</v></c>');
    expect(saved).toContain('<c r="B3"><v>8</v></c>');
    expect(saved).toContain('SUM(A1:A2)');
  });

  test('the hold ends when the active cell can take text', async () => {
    const s = await open(sheet({ B2: ALONE }), 'B2');
    s.key('7');
    const { held, target } = editingOf(s.v)!;
    const refuse = (refusal: NonNullable<typeof held>) => ({ ok: false, refusal }) as const;
    expect(heldEntry({ held, target, refuse })).toMatchObject({ refusal: { subject: 'S!B2' } });
    const free = { ...target!.selection, active: parseCellRef('B3')! };
    expect(heldEntry({ held, target: { ...target!, selection: free }, refuse })).toBeNull();
  });
});
