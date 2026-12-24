// The grid moves under the presses that an open formula takes (`pick-press.ts`). A refused commit
// shows a message, and the first pick clears it: its room above the grid goes, and other cells come
// under a pointer that did not move. A press, a drag and a double-click then still name the cells
// that the user pointed at. ECMA-376 Part 1, 18.17.2.3 says what a reference designates, and nothing
// about a pointer, so these tests hold the rule, for both fields.
//
// happy-dom lays nothing out. So the page here places the grid from the height of the message at
// each read, as a browser does, and each event goes to the element at the point of the pointer. No
// test moves the grid by hand. The same steps run with the message in three places: in the strip
// above the grid, in a page element above the grid that waits for no release, and below the grid.

import { afterEach, describe, expect, test } from 'bun:test';
import { Window } from 'happy-dom';
import { c, row, type FixtureSheet } from '../../../../../scripts/fixtures/builder.ts';
import { flushEditor } from './flush-editor.ts';
import {
  active,
  at,
  caret,
  content,
  D1,
  destroyEditors,
  draft,
  key,
  mount,
  type,
  win,
} from './formula-draft-mount.ts';

afterEach(destroyEditors);

type Place = 'strip' | 'page' | 'below';
type Field = 'cell' | 'bar';
interface Point {
  readonly clientX: number;
  readonly clientY: number;
}

const SHEET: FixtureSheet = {
  name: 'Costs',
  headings: true,
  rows: Array.from({ length: 60 }, (_, i) =>
    row(i + 1, [c(`B${i + 1}`, i + 1), c(`C${i + 1}`, (i + 1) * 10)])
  ).join(''),
};
/** The room of the page before the grid, and the height of a row, in pixels. */
const TOP = 60;
const ROW = 20;
const CTRL = { ctrlKey: true } as const;
const ALT = { altKey: true } as const;
const TOUCH = { pointerType: 'touch' } as const;

/** An editor whose refusal shows in `place`, `height` pixels high, with `text` open in D1. */
async function openIn(where: Field, place: Place, text: string, height = 29) {
  const window = new Window();
  const doc = window.document as unknown as Document;
  const page = doc.createElement('div');
  page.className = 'xlsx-editor';
  // The host page can hold the editor in an element that takes the focus.
  page.tabIndex = -1;
  const message = doc.createElement('div');
  message.className = place === 'page' ? 'page-message' : 'xlsx-status-strip';
  message.append(doc.createElement('span'));
  const style = doc.createElement('style');
  page.append(style, message);
  doc.body.append(page);
  const m = await mount({ sheets: [SHEET], page });
  const natural = () => (m.editor.snapshot().refusal ? height : 0);
  const show = () => {
    style.textContent = `.xlsx-status-strip, .page-message { height: ${natural()}px }`;
  };
  show();
  m.editor.subscribe(show);
  /** The room of the message now: the inline height of a hold wins over the stylesheet. */
  const room = () => Number.parseFloat(win(page).getComputedStyle(message).height);
  const top = () => TOP + (place === 'below' ? 0 : room());
  const rect = m.stage.getBoundingClientRect();
  m.stage.getBoundingClientRect = () => ({ ...rect, left: 0, top: top() }) as DOMRect;
  Object.defineProperty(m.scroller, 'clientHeight', { get: () => 400 - room() });
  const field = where === 'cell' ? m.input : m.bar;
  m.editor.select(D1);
  flushEditor(m.editor);
  if (where === 'cell') m.editor.beginEdit('', 'enter');
  else {
    m.bar.focus();
    m.bar.setSelectionRange(0, m.bar.value.length);
  }
  type(field, text);
  flushEditor(m.editor);

  /** The middle of a cell in the window, as the grid shows it now. */
  const point = (ref: string): Point => {
    const p = at(m, ref);
    return { clientX: p.clientX, clientY: p.clientY + top() };
  };
  /** The row (1-based) that shows at a point now. */
  const rowAt = ({ clientY }: Point) => {
    const heads = [...m.host.querySelectorAll<HTMLElement>('.xlsx-row-heads [data-row]')];
    const near = (el: HTMLElement) =>
      Math.abs(point(`B${Number(el.dataset.row) + 1}`).clientY - clientY);
    return Number(heads.sort((a, b) => near(a) - near(b))[0]!.dataset.row) + 1;
  };
  /** The element at a point: the message, or the grid. */
  const target = ({ clientY }: Point): Element => {
    const from = place === 'below' ? TOP + 400 - room() : TOP;
    return clientY >= from && clientY < from + room() ? message.firstElementChild! : m.stage;
  };
  /** Sends an event, and returns whether the browser does its own action for it. */
  const send = (
    name: string,
    p: Point,
    { detail = 0, on, ...init }: PointerEventInit & { on?: Element } = {}
  ): boolean => {
    const W = win(m.stage);
    const Type =
      name.startsWith('pointer') || name.endsWith('capture') ? W.PointerEvent : W.MouseEvent;
    const base = { bubbles: true, cancelable: true, button: 0, pointerId: 1, pointerType: 'mouse' };
    const e = new Type(name, { ...base, detail, ...p, ...init });
    (on ?? target(p)).dispatchEvent(e);
    // A browser moves the focus from a field that a press leaves.
    if (name === 'mousedown' && !e.defaultPrevented) page.focus();
    return !e.defaultPrevented;
  };
  // A canceled `pointerdown` leaves out the `mousedown` and the `mouseup`, not the `click`.
  let mouse = true;
  /** A press as the browser counts it. It paints while the button is down. */
  const down = (p: Point, detail = 1, init: PointerEventInit = {}) => {
    // One hit test gives the target of both events.
    const on = target(p);
    mouse = send('pointerdown', p, { buttons: 1, on, ...init });
    if (mouse) send('mousedown', p, { buttons: 1, detail, on, ...init });
    flushEditor(m.editor);
  };
  const move = (p: Point, init: PointerEventInit = {}) => {
    send('pointermove', p, { button: -1, buttons: 1, on: m.stage, ...init });
    flushEditor(m.editor);
  };
  const up = (p: Point, detail = 1, init: PointerEventInit = {}) => {
    send('pointerup', p, { on: m.stage, ...init });
    if (mouse) send('mouseup', p, { detail, ...init });
    send('click', p, { detail, ...init });
    if (detail === 2) send('dblclick', p, { detail, ...init });
    flushEditor(m.editor);
  };
  const click = (p: Point, detail = 1, init: PointerEventInit = {}) => {
    down(p, detail, init);
    up(p, detail, init);
  };
  /** A tap: the browser sends its mouse events after the release, at what shows then. */
  const tap = (p: Point, detail = 1, init: PointerEventInit = {}) => {
    mouse = send('pointerdown', p, { ...TOUCH, buttons: 1, ...init });
    send('pointerup', p, { ...TOUCH, on: m.stage, ...init });
    flushEditor(m.editor);
    for (const name of mouse ? ['mousedown', 'mouseup', 'click'] : ['click'])
      send(name, p, { detail, ...init });
    if (detail === 2) send('dblclick', p, { detail, ...init });
    flushEditor(m.editor);
  };
  /** Commit with Enter, which the store refuses: the message shows. */
  const refuse = () => {
    if (where === 'cell') key(field, 'Enter');
    else expect(m.editor.commitEdit('down').ok).toBe(false);
    flushEditor(m.editor);
    expect([draft(m), room()]).toEqual([text, height]);
  };
  const undo = () => key(field, 'z', CTRL);
  const held = () => [message.hasAttribute('data-held'), message.style.height];
  const said = () => m.editor.snapshot().refusal?.code ?? null;
  return {
    ...m,
    ...{ field, page, message, room, point, rowAt, send, down, move, up, click, tap, refuse },
    ...{ undo, held, said, focused: () => m.doc.activeElement === field },
  };
}

const right = (p: Point, clientX: number): Point => ({ ...p, clientX });

for (const where of ['cell', 'bar'] as const)
  for (const place of ['strip', 'page', 'below'] as const)
    describe(`the ${where}, with the message ${{ strip: 'in the strip', page: 'of the page', below: 'below the grid' }[place]}`, () => {
      const start = async (text = '=SUM(') => {
        const m = await openIn(where, place, text);
        m.refuse();
        return { ...m, b10: m.point('B10') };
      };
      const moves = place !== 'below';

      test('a drag to the side after a refused commit stays on its row', async () => {
        const m = await start();
        const c10 = m.point('C10');
        m.down(m.b10);
        expect([draft(m), m.said()]).toEqual(['=SUM(B10', null]);
        for (const x of [m.b10.clientX + 6, c10.clientX - 3, c10.clientX]) m.move(right(m.b10, x));
        m.up(c10);
        expect([draft(m), m.focused(), active(m)]).toEqual(['=SUM(B10:C10', true, D1]);
        // The message has gone, so the grid did move.
        expect([m.room(), m.rowAt(m.b10) === 10]).toEqual([0, !moves]);
        m.undo();
        expect(draft(m)).toBe('=SUM(');
      });

      test('a move of 6 pixels inside the cell adds no row', async () => {
        const m = await start();
        m.down(m.b10);
        m.move(right(m.b10, m.b10.clientX + 6));
        m.up(right(m.b10, m.b10.clientX + 6));
        expect(draft(m)).toBe('=SUM(B10');
      });

      test('a drag to another row ends on the row that shows there', async () => {
        const m = await start();
        m.down(m.b10);
        const c14 = m.point('C14');
        for (const part of [0.25, 0.5, 0.75, 1])
          m.move({
            clientX: m.b10.clientX + (c14.clientX - m.b10.clientX) * part,
            clientY: m.b10.clientY + (c14.clientY - m.b10.clientY) * part,
          });
        expect(draft(m)).toBe('=SUM(B10:C14');
        m.move(m.point('B7'));
        m.up(m.point('B7'));
        expect(draft(m)).toBe('=SUM(B7:B10');
      });

      for (const by of ['click', 'tap'] as const) {
        test(`a double ${by} points at the cell of the first one, as one step`, async () => {
          const m = await start();
          for (const detail of [1, 2, 3, 4]) {
            m[by](m.b10, detail);
            expect([draft(m), m.field.value, caret(m.field)]).toEqual([
              '=SUM(B10',
              '=SUM(B10',
              [8, 8],
            ]);
            expect([m.focused(), active(m), m.said()]).toEqual([true, D1, null]);
          }
          m.undo();
          expect(draft(m)).toBe('=SUM(');
          key(m.field, 'z', { ...CTRL, shiftKey: true });
          expect(draft(m)).toBe('=SUM(B10');
          // Nothing else waits for a redo.
          key(m.field, 'z', { ...CTRL, shiftKey: true });
          expect(draft(m)).toBe('=SUM(B10');
          type(m.field, ')');
          expect(m.editor.commitEdit().ok).toBe(true);
          expect(content(m, 'D1')).toBe('=SUM(B10)');
        });

        test(`a double ${by} with the modifier adds the cell once`, async () => {
          const m = await openIn(where, place, '=SUM(B2');
          m[by](m.point('B5'), 1, ALT);
          expect([draft(m), m.said()]).toEqual(['=SUM(B2', 'formula-reference']);
          const b10 = m.point('B10');
          for (const detail of [1, 2, 3]) {
            m[by](b10, detail, CTRL);
            expect([draft(m), m.said()]).toEqual(['=SUM(B2,B10', null]);
          }
          key(m.field, 'z', { ...CTRL, shiftKey: true });
          expect(draft(m)).toBe('=SUM(B2,B10');
          m.undo();
          expect(draft(m)).toBe('=SUM(B2');
        });
      }

      test('a repeated press that no argument can follow gives no false refusal', async () => {
        const m = await start('=ROUND(');
        for (const detail of [1, 2]) {
          m.click(m.b10, detail, CTRL);
          expect([draft(m), m.said()]).toEqual(['=ROUND(B10', null]);
        }
      });

      test('a second press that becomes a drag starts from the cell of the first one', async () => {
        const m = await start();
        const c10 = m.point('C10');
        m.click(m.b10);
        m.down(m.b10, 2);
        m.move(right(m.b10, m.b10.clientX + 6));
        expect(draft(m)).toBe('=SUM(B10');
        m.move(right(m.b10, c10.clientX));
        m.up(right(m.b10, c10.clientX), 2);
        expect(draft(m)).toBe('=SUM(B10:C10');
        m.undo();
        expect(draft(m)).toBe('=SUM(B10');
      });

      test('a later press at the same place takes the cell that shows there', async () => {
        const m = await start();
        m.click(m.b10);
        const shown = m.rowAt(m.b10);
        expect(shown === 10).toBe(!moves);
        m.click(m.b10);
        expect(draft(m)).toBe(`=SUM(B${shown}`);
      });

      for (const [between, act] of [
        ['a typed comma', (m: Awaited<ReturnType<typeof start>>) => type(m.field, ',')],
        [
          'a wheel',
          (m: Awaited<ReturnType<typeof start>>) => {
            m.stage.dispatchEvent(
              new (win(m.stage).WheelEvent)('wheel', { bubbles: true, deltaY: 1 })
            );
          },
        ],
      ] as const)
        test(`after ${between}, the second press takes the cell that shows there`, async () => {
          const m = await start();
          m.click(m.b10);
          act(m);
          const next = `B${m.rowAt(m.b10)}`;
          m.click(m.b10, 2);
          expect(draft(m)).toBe(between === 'a wheel' ? `=SUM(${next}` : `=SUM(B10,${next}`);
        });

      test('a scroll of the user in the drag takes the row that it brought', async () => {
        for (const moved of [false, true]) {
          const m = await start();
          m.down(m.b10);
          if (moved) m.move(right(m.b10, m.b10.clientX + 6));
          m.scroller.scrollTop = 5 * ROW;
          m.scroller.dispatchEvent(new (win(m.scroller).Event)('scroll'));
          flushEditor(m.editor);
          m.move(right(m.b10, m.b10.clientX + 12));
          m.up(right(m.b10, m.b10.clientX + 12));
          expect(m.rowAt(m.b10)).toBeGreaterThan(13);
          expect(draft(m)).toMatch(/^=SUM\(B10:B1[4-9]$/);
        }
      });
    });

describe('the room of the message in the strip', () => {
  const start = async () => {
    const m = await openIn('cell', 'strip', '=SUM(');
    m.refuse();
    return { ...m, b10: m.point('B10') };
  };

  test('a press that writes keeps it until the release, also in a repeated press', async () => {
    const m = await start();
    m.down(m.b10);
    expect([m.held(), m.room()]).toEqual([[true, '29px'], 29]);
    m.up(m.b10);
    expect([m.held(), m.room()]).toEqual([[false, ''], 0]);
    // A message that comes before the second press goes with it.
    expect(m.editor.selectReference('???').ok).toBe(false);
    m.down(m.point('B10'), 2, CTRL);
    expect(m.held()).toEqual([true, '29px']);
    m.up(m.point('B10'), 2, CTRL);
    expect(m.held()).toEqual([false, '']);
  });

  for (const end of [
    'pointercancel',
    'lostpointercapture',
    'Escape',
    'a move with no button',
    'an unmounted surface',
  ] as const)
    test(`${end} ends the hold and puts the draft back`, async () => {
      const m = await start();
      m.down(m.b10);
      m.move(m.point('C12'));
      expect(draft(m)).toBe('=SUM(B10:C12');
      // Another pointer ends neither the drag nor the hold.
      const other = { ...TOUCH, pointerId: 2, on: m.stage };
      for (const name of ['pointerup', 'pointercancel', 'lostpointercapture'])
        m.send(name, m.b10, other);
      m.send('pointermove', m.b10, { ...other, pointerType: 'pen', buttons: 0 });
      expect([m.held()[0], draft(m)]).toEqual([true, '=SUM(B10:C12']);
      if (end === 'Escape') key(m.field, 'Escape');
      else if (end === 'an unmounted surface') m.editor.detach();
      else if (end === 'a move with no button') m.move(m.b10, { buttons: 0 });
      else m.send(end, m.b10, { on: m.stage });
      expect(m.held()).toEqual([false, '']);
      if (end !== 'an unmounted surface') expect(draft(m)).toBe('=SUM(');
    });

  test('a window that loses the focus ends the hold only, and the drag stays on its row', async () => {
    const m = await start();
    m.down(m.b10);
    const W = win(m.stage) as unknown as Window;
    W.dispatchEvent(new W.Event('blur'));
    flushEditor(m.editor);
    expect([m.held(), m.room()]).toEqual([[false, ''], 0]);
    m.move(right(m.b10, m.point('C10').clientX));
    m.up(right(m.b10, m.point('C10').clientX));
    expect(draft(m)).toBe('=SUM(B10:C10');
  });

  test('a refused press holds nothing: its message shows at once', async () => {
    const m = await openIn('cell', 'strip', '=SUM(B2');
    m.down(m.point('B10'), 1, ALT);
    expect([m.held(), m.room()]).toEqual([[false, ''], 29]);
  });
});

for (const where of ['cell', 'bar'] as const)
  describe(`a message covers the cell of a press that the ${where} refused`, () => {
    // In a narrow editor the message has two lines, and covers row 1.
    const cover = async (init: PointerEventInit, by: 'click' | 'tap' = 'click') => {
      const m = await openIn(where, 'strip', '=ROUND(101', 47);
      const b1 = m.point('B1');
      m[by](b1, 1, init);
      expect([m.said(), m.room(), m.focused()]).toEqual(['formula-reference', 47, true]);
      return { ...m, b1 };
    };
    const same = (m: Awaited<ReturnType<typeof cover>>) =>
      expect([draft(m), m.focused(), active(m), caret(m.field)]).toEqual([
        '=ROUND(101',
        true,
        D1,
        [10, 10],
      ]);

    for (const [name, init] of [
      ['Control', CTRL],
      ['Alt', ALT],
    ] as const) {
      for (const by of ['click', 'tap'] as const)
        test(`a double ${by} with ${name} keeps the keyboard in the formula`, async () => {
          const m = await cover(init, by);
          for (const detail of [2, 3]) {
            m[by](m.b1, detail, init);
            same(m);
          }
          type(m.field, ',0)');
          expect(m.editor.commitEdit().ok).toBe(true);
          expect(content(m, 'D1')).toBe('=ROUND(101,0)');
        });

      test(`a later press with ${name} on the same place keeps the keyboard too`, async () => {
        const m = await cover(init);
        m.click(m.b1, 1, init);
        m.click(m.b1, 1, init);
        same(m);
      });
    }

    test('a double-click on the message opens no other edit, after an earlier press there', async () => {
      const m = await openIn(where, 'strip', '=ROUND(101', 47);
      m.editor.cancelEdit();
      m.scroller.focus();
      const b1 = m.point('B1');
      m.click(b1);
      m.editor.beginEdit('=ROUND(101', 'enter');
      m.field.focus();
      m.field.setSelectionRange(10, 10);
      flushEditor(m.editor);
      m.tap(b1, 1, ALT);
      m.tap(b1, 2, ALT);
      m.field.setSelectionRange(3, 3);
      m.tap(b1, 3, ALT);
      expect([draft(m), caret(m.field), m.focused()]).toEqual(['=ROUND(101', [3, 3], true]);
    });

    test('a first press with no key on the message is for its text', async () => {
      const m = await cover(CTRL);
      m.click(m.b1);
      expect([draft(m), m.focused()]).toEqual(['=ROUND(101', false]);
    });

    test('a press on the message first, and then on the grid, starts a new series', async () => {
      const m = await cover(CTRL);
      m.click(m.b1);
      m.field.focus();
      m.tap(m.point('B4'), 1, ALT);
      expect(m.focused()).toBe(true);
      same(m);
    });
  });

describe('a double-click on a stored formula whose commit moved the grid', () => {
  test('a third click selects its whole text, and writes no reference', async () => {
    const m = await openIn('cell', 'page', '=B1+B2');
    expect(m.editor.commitEdit().ok).toBe(true);
    m.editor.select({ row: 4, col: 3 });
    flushEditor(m.editor);
    // The message is in view, and the first click takes it away.
    expect(m.editor.selectReference('???').ok).toBe(false);
    const d1 = m.point('D1');
    m.click(d1);
    m.click(d1, 2);
    expect([draft(m), m.rowAt(d1)]).toEqual(['=B1+B2', 2]);
    for (const detail of [3, 4]) {
      m.click(d1, detail);
      expect([draft(m), caret(m.input), active(m)]).toEqual(['=B1+B2', [0, 6], D1]);
    }
    // A press that starts another series, on a selected reference, picks the cell that shows there.
    m.input.setSelectionRange(4, 6);
    m.click(d1);
    expect(draft(m)).toBe('=B1+D2');
  });
});
