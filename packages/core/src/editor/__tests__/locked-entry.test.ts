// A value typed in a locked cell of a protected sheet (`x:sheetProtection/@sheet`,
// `CT_SheetProtection`, ECMA-376 Part 1, 18.3.1.85, and `x:protection/@locked`,
// `CT_CellProtection`, 18.8.33) is refused, and Enter and Tab then stay, so the next value replaces
// no other cell. With no typed text, the keys step through a form as before. The standard states no
// keys, so the rules are rules of the editor. Each case reads the cells of the saved file again.

import { afterEach, describe, expect, test } from 'bun:test';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import en from '../../../../i18n/en.json';
import type { XlsxEditorInstance } from '../index.ts';
import {
  child,
  formatCellRef,
  readXlsx,
  sheetIndex,
  workbookIndex,
  xmlPartOf,
} from '../../store/index.ts';
import { flushEditor } from './flush-editor.ts';
import { mountConnected } from './connected-mount.ts';

let viewers: XlsxEditorInstance[] = [];
afterEach(() => {
  for (const v of viewers) v.destroy();
  viewers = [];
});

const OPEN = { s: 1 };
const UNLOCKED =
  '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyProtection="1"><protection locked="0"/></xf>';
/** A form: `A1`, `B1`, and `A3` are locked labels, and the other cells take amounts. */
const VALUES = { A1: '11', B1: '12', C1: '13', A2: '21', B2: '22', C2: '23', A3: '31', B3: '32' };
const form = (protect = '<sheetProtection sheet="1"/>') =>
  buildXlsx({
    sheets: [
      {
        name: 'S',
        rows:
          row(1, [c('A1', 11), c('B1', 12), c('C1', 13, OPEN)]) +
          row(2, [c('A2', 21, OPEN), c('B2', 22, OPEN), c('C2', 23, OPEN)]) +
          row(3, [c('A3', 31), c('B3', 32, OPEN)]),
        beforeMerges: protect,
      },
    ],
    styles: { cellXfs: [UNLOCKED] },
  });
const BACK = { shiftKey: true };
const KEYS = [
  ['Enter', {}],
  ['Shift+Enter', BACK],
  ['Tab', {}],
  ['Shift+Tab', BACK],
] as const;
const LOCKED = { code: 'locked', lock: 'cell' };
const message = (ref: string) => en.editing.refused.locked.replace('{subject}', ref);

async function open(go: string, bytes = form()) {
  const { viewer: v, win, input, scroller } = await mountConnected(viewers, bytes);
  const W = win as unknown as typeof globalThis;
  const s = {
    v,
    /** Press a key where the keyboard is. False when the editor took it. */
    key(k: string, init: KeyboardEventInit = {}) {
      const el = v.snapshot().editing ? input : scroller;
      const e = new W.KeyboardEvent('keydown', {
        key: k.replace('Shift+', ''),
        bubbles: true,
        cancelable: true,
        ...init,
      });
      const left = el.dispatchEvent(e);
      flushEditor(v);
      return left;
    },
    keys: (...all: string[]) => all.forEach((k) => s.key(k)),
    compose() {
      scroller.dispatchEvent(new W.CompositionEvent('compositionstart', { bubbles: true }));
      flushEditor(v);
    },
    go: (ref: string) => expect(v.selectReference(ref).ok).toBe(true),
    active: () => v.snapshot().activeCell?.ref,
    doc: scroller.ownerDocument,
    live: () => scroller.ownerDocument.querySelector('[aria-live]')?.textContent,
    /** The values in the saved workbook. */
    values() {
      const r = readXlsx(v.save()!);
      if (!r.ok) throw new Error('the saved file did not open');
      const part = xmlPartOf(r.pkg, workbookIndex(r.pkg)!.sheets[0]!.partName)!;
      const out: Record<string, string> = {};
      for (const e of sheetIndex(part).cells.values()) {
        const text = child(e.el, 'x:v')?.children[0];
        if (text?.type === 'text') out[formatCellRef(e)] = text.value;
      }
      return out;
    },
  };
  s.go(go);
  return s;
}

describe('a value typed in a locked cell', () => {
  test('two values with Enter, or with Tab, replace no amount', async () => {
    const s = await open('A1');
    s.keys('7', 'Enter', '8', 'Enter');
    expect([s.active(), s.v.snapshot().refusal]).toMatchObject(['A1', LOCKED]);
    s.go('A3');
    s.keys('6', 'Tab', '5', 'Tab');
    expect([s.active(), s.v.snapshot().refusal]).toMatchObject(['A3', LOCKED]);
    expect([s.v.snapshot().canUndo, s.values()]).toEqual([false, VALUES]);
  });

  test('each key, a held key, a range, and a save in between keep the cell and the message', async () => {
    const s = await open('A1');
    for (const ref of ['A3', 'A3:B3'])
      for (const [k, init] of KEYS) {
        s.go(ref);
        for (const digit of ['7', '8']) {
          s.key(digit);
          expect(s.v.save()).not.toBeNull();
          for (const repeat of [false, true]) {
            expect([k, s.key(k, { ...init, repeat })]).toEqual([k, false]);
            const { refusal, selectionRef } = s.v.snapshot();
            expect([k, s.active(), selectionRef, refusal]).toMatchObject([k, 'A3', ref, LOCKED]);
          }
        }
      }
    expect([s.v.snapshot().canUndo, s.values()]).toEqual([false, VALUES]);
  });

  test('an input method, Backspace, and the formula bar hold the keys too', async () => {
    const s = await open('A1');
    for (const enter of [
      () => s.compose(),
      () => s.key('Backspace'),
      () => void expect(s.v.setEditText('7')).toMatchObject({ ok: false, refusal: LOCKED }),
    ]) {
      s.go('A1');
      enter();
      for (const move of ['down', 'up', 'right', 'left'] as const)
        expect(s.v.commitEdit(move)).toMatchObject({ ok: false, refusal: LOCKED });
      s.keys('Enter', 'Tab');
      expect(s.active()).toBe('A1');
    }
  });

  test('F2 after the typed text does not end the hold', async () => {
    const s = await open('A1');
    s.keys('7', 'F2', 'Enter', '8', 'Enter');
    expect([s.active(), s.values()]).toEqual(['A1', VALUES]);
  });

  test('the message says how to go on, again for each key that ends an entry', async () => {
    const s = await open('A1');
    const said = message('A1');
    expect(said).toContain('press an arrow key in the grid or select an unlocked cell');
    const heard: string[] = [];
    let last = s.live();
    for (const [k, repeat] of [['7'], ['Enter'], ['Enter', true], ['8'], ['Tab']] as const) {
      s.key(k, { repeat: repeat === true });
      if (s.live() !== last) heard.push(k);
      last = s.live();
      expect(last?.trim()).toBe(said);
    }
    expect(heard).toEqual(['7', 'Enter', '8', 'Tab']);
  });

  test('a move or a dismissal goes on, and the next value lands with one undo step', async () => {
    const goes = [
      ['an arrow', (s: Awaited<ReturnType<typeof open>>) => s.key('ArrowDown'), 'A2'],
      ['a reference', (s: Awaited<ReturnType<typeof open>>) => s.go('B2'), 'B2'],
      [
        'a dismissal and Enter',
        (s: Awaited<ReturnType<typeof open>>) => (s.v.dismissRefusal(), s.key('Enter')),
        'A2',
      ],
    ] as const;
    for (const [name, go, lands] of goes) {
      const s = await open('A1');
      s.keys('7', 'Enter');
      go(s);
      expect([name, s.active(), s.v.snapshot().refusal]).toEqual([name, lands, null]);
      s.keys('9', 'Enter');
      expect([name, s.values()]).toEqual([name, { ...VALUES, [lands]: '9' }]);
      expect(s.v.undo().ok).toBe(true);
      expect([name, s.v.snapshot().canUndo, s.values()]).toEqual([name, false, VALUES]);
    }
  });

  test('Escape keeps the message, and the next Tab leaves the grid', async () => {
    const s = await open('A1');
    s.keys('7', 'Tab', 'Escape');
    expect([s.active(), s.v.snapshot().refusal]).toMatchObject(['A1', LOCKED]);
    // The browser takes the key: the grid is no keyboard trap (WCAG 2.1.2).
    expect(s.key('Tab')).toBe(true);
  });

  test('in the grid, a key that stays after Escape says the message again', async () => {
    for (const [k, init] of KEYS) {
      const s = await open('A3');
      s.keys('7', 'Tab', 'Escape');
      expect([k, s.live()]).toEqual([k, en.grid.exitHint]);
      // Shift+Tab and Tab use the armed exit first, and the next one stays.
      if (k.endsWith('Tab')) expect([k, s.key(k, init)]).toEqual([k, true]);
      expect([k, s.key(k, init)]).toEqual([k, false]);
      expect([k, s.active(), s.live()]).toEqual([k, 'A3', message('A3')]);
      // A held key and more typing find the message in the region, so nothing is said twice.
      s.key(k, { ...init, repeat: true });
      expect([k, s.live()]).toEqual([k, message('A3')]);
      expect(s.values()).toEqual(VALUES);
    }
  });

  test('from the formula bar, a key in the grid after Escape says the message again', async () => {
    for (const [k, init] of KEYS) {
      const s = await open('A3');
      const bar = s.doc.body.appendChild(s.doc.createElement('textarea'));
      bar.focus();
      expect(s.v.setEditText('7')).toMatchObject({ ok: false, refusal: LOCKED });
      expect(s.v.commitEdit('right')).toMatchObject({ ok: false, refusal: LOCKED });
      expect([k, s.live()?.trim()]).toEqual([k, message('A3')]);
      // The end of the task of the key, then Escape in the bar: the grid takes the keyboard.
      await new Promise((done) => setTimeout(done, 0));
      s.v.focus();
      expect([k, s.live()]).toEqual([k, 'A3, 31']);
      expect([k, s.key(k, init), s.active()]).toEqual([k, false, 'A3']);
      expect([k, s.live()]).toEqual([k, message('A3')]);
      s.key(k, { ...init, repeat: true });
      expect([k, s.live()]).toEqual([k, message('A3')]);
      expect(s.values()).toEqual(VALUES);
      bar.remove();
    }
  });

  test('typing with no other words between says the message once', async () => {
    const s = await open('A1');
    s.key('7');
    const first = s.live();
    s.keys('8', '9', 'Backspace');
    expect(s.live()).toBe(first);
    // Other words, here the zoom, end the repeat: the next character says it again.
    s.v.setZoom(1.5);
    expect(s.live()).not.toContain('A1');
    s.key('8');
    expect(s.live()).toBe(message('A1'));
  });
});

describe('with no typed text, Enter and Tab step through a form', () => {
  test('over locked and unlocked cells, also after F2, a clear, or a write from code', async () => {
    const s = await open('A1');
    const visit = (from: string, k: string, init: KeyboardEventInit = {}, first?: () => void) => {
      s.go(from);
      first?.();
      s.key(k, init);
      return s.active();
    };
    expect(visit('A1', 'Tab')).toBe('B1');
    expect(visit('B1', 'Tab')).toBe('C1');
    expect(visit('B1', 'Tab', BACK)).toBe('A1');
    expect(visit('A1', 'Enter')).toBe('A2');
    expect(visit('A3', 'Enter', BACK)).toBe('A2');
    for (const first of [
      () => s.key('F2'),
      () => s.key('Delete'),
      () => void s.v.beginEdit(),
      () => void s.v.enterValue('7'),
    ]) {
      expect(visit('A1', 'Enter', {}, first)).toBe('A2');
      expect(visit('A3', 'Tab', {}, first)).toBe('B3');
    }
    // `first` never reaches an unlocked cell.
    expect([s.v.snapshot().canUndo, s.values()]).toEqual([false, VALUES]);
  });

  test('a value in an unlocked cell commits and moves, past a locked cell too', async () => {
    const s = await open('A2');
    s.keys('1', 'Enter');
    expect(s.active()).toBe('A3');
    s.keys('Tab', '2', 'Enter');
    expect(s.values()).toEqual({ ...VALUES, A2: '1', B3: '2' });
  });

  test('a sheet with no protection takes the value in each cell', async () => {
    const s = await open('A1', form('<sheetProtection sheet="0"/>'));
    s.keys('7', 'Enter', '8', 'Enter');
    expect(s.values()).toEqual({ ...VALUES, A1: '7', A2: '8' });
  });
});
