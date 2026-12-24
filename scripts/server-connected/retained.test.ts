import { afterEach, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { Window } from 'happy-dom';
import { retained } from './page/retained';
import type { EditorConnectionState } from '../../packages/core/src/editor/connected-editor';
import type {
  ConnectionCommand,
  ConnectionOp,
} from '../../packages/core/src/editor/connection/types';

const realConfirm = globalThis.confirm;
afterEach(() => {
  globalThis.confirm = realConfirm;
});

test('a refused formula and an open draft keep their line breaks and labels', () => {
  const win = new Window();
  const page = readFileSync(new URL('./page/index.html', import.meta.url), 'utf8');
  const doc = new win.DOMParser().parseFromString(page, 'text/html') as unknown as Document;
  const show = retained(() => false, doc);
  const formula = 'B2*\nC2';
  const draft = 'first line\nsecond line';
  show(
    {
      pending: [],
      unconfirmed: [
        {
          inputId: 1,
          reason: 'refused',
          command: {
            kind: 'edit',
            selectionBefore: null,
            selectionAfter: null,
            ops: [
              {
                op: 'setCellValue',
                sheet: 'Items',
                ref: 'D2',
                value: { type: 'formula', text: formula },
              },
            ],
          },
        },
      ],
    },
    true,
    draft
  );
  const field = doc.querySelector<HTMLTextAreaElement>('textarea#kept-value')!;
  const label = doc.querySelector('label[for="kept-value"]')!;
  expect(field.readOnly).toBe(true);
  expect(field.hidden).toBe(false);
  expect(label.textContent).toBe('Items!D2');
  expect(field.value).toBe('=' + formula);
  doc.querySelector<HTMLButtonElement>('#next')!.click();
  expect(label.textContent).toBe('Open draft');
  expect(field.value).toBe(draft);
  doc.querySelector<HTMLButtonElement>('#previous')!.click();
  expect(field.value).toBe('=' + formula);
  show(null);
  expect(field.value).toBe('');
  expect(doc.querySelector<HTMLElement>('#kept')!.hidden).toBe(true);
});

test('a refused edit, an unknown outcome and a pending edit each say what happened', () => {
  const win = new Window();
  const page = readFileSync(new URL('./page/index.html', import.meta.url), 'utf8');
  const doc = new win.DOMParser().parseFromString(page, 'text/html') as unknown as Document;
  const show = retained(() => false, doc);
  const command = { kind: 'undo' } as const;
  const text = (id: string) => doc.querySelector(id)!.textContent;
  const unconfirmed = [
    { inputId: 1, reason: 'write-capacity', command },
    { inputId: 2, reason: 'request-expired', command },
  ];
  const pending = [{ inputId: 3, state: 'in-flight', cancelRequested: false, command }] as const;
  show({ unconfirmed: unconfirmed.slice(0, 1), pending });
  expect(text('#kept-count')).toBe('Refused edit 1 of 1');
  expect(text('#kept-reason')).toContain('did not apply');
  // A later edit changes the count. The reader chooses when to see it.
  show({ unconfirmed, pending });
  expect(text('#kept-count')).toBe('Refused edit 1 of 2');
  doc.querySelector<HTMLButtonElement>('#next')!.click();
  expect(text('#kept-count')).toBe('Unconfirmed edit 2 of 2');
  expect(text('#kept-reason')).toContain('might have applied');
  doc.querySelector<HTMLButtonElement>('#previous')!.click();
  show({ unconfirmed, pending });
  expect(text('#kept-count')).toBe('Refused edit 1 of 2');
  show({ unconfirmed, pending }, true);
  expect(text('#kept-count')).toBe('Refused edit 1 of 3');
  doc.querySelector<HTMLButtonElement>('#next')!.click();
  doc.querySelector<HTMLButtonElement>('#next')!.click();
  expect(text('#kept-count')).toBe('Unconfirmed edit 3 of 3');
  expect(text('#kept-reason')).toBe('The server might have applied this edit.');
  expect(doc.querySelector<HTMLElement>('#dismiss')!.hidden).toBe(true);
});

test('a refused edit stays in front of the undo that waited behind it', () => {
  const win = new Window();
  const page = readFileSync(new URL('./page/index.html', import.meta.url), 'utf8');
  const doc = new win.DOMParser().parseFromString(page, 'text/html') as unknown as Document;
  const show = retained(() => false, doc);
  const command = { kind: 'undo' } as const;
  show({ unconfirmed: [], pending: [] });
  show({
    unconfirmed: [
      { inputId: 1, reason: 'write-capacity', command },
      { inputId: 2, reason: 'history-base-changed', command },
    ],
    pending: [],
  });
  expect(doc.querySelector('#kept-count')!.textContent).toBe('Refused edit 1 of 2');
  expect(doc.querySelector('#kept-reason')!.textContent).toContain('no room');
  doc.querySelector<HTMLButtonElement>('#next')!.click();
  expect(doc.querySelector('#kept-reason')!.textContent).toContain('was not sent');
});

type Kept = EditorConnectionState['unconfirmed'][number];
type Waiting = EditorConnectionState['pending'][number];
const edit = (...ops: ConnectionOp[]): ConnectionCommand => ({
  kind: 'edit',
  selectionBefore: null,
  selectionAfter: null,
  ops,
});
const enter = (ref: string, value: number, sheet = 'Invoices') =>
  edit({ op: 'setCellValue', sheet, ref, value: { type: 'number', value } });
const clear = edit({ op: 'clearValues', sheet: 'Invoices', ref: 'H4:H11' });
const refuse = (inputId: number, command: ConnectionCommand, reason = 'write-capacity'): Kept => ({
  inputId,
  reason,
  command,
});
const wait = (inputId: number, command: ConnectionCommand): Waiting => ({
  inputId,
  state: 'in-flight',
  cancelRequested: false,
  command,
});

/** The panel over a list that `cancel` changes, as the session does. */
function open() {
  const win = new Window();
  const page = readFileSync(new URL('./page/index.html', import.meta.url), 'utf8');
  const doc = new win.DOMParser().parseFromString(page, 'text/html') as unknown as Document;
  const cancelled: number[] = [];
  const questions: string[] = [];
  let now: [Kept[], Waiting[], boolean, string | null] = [[], [], false, null];
  const paint = retained((id) => {
    cancelled.push(id);
    show(
      now[0].filter((u) => u.inputId !== id),
      now[1],
      now[2],
      now[3]
    );
    return true;
  }, doc);
  function show(
    unconfirmed: Kept[],
    pending: Waiting[] = [],
    interrupted = false,
    draft: string | null = null
  ) {
    now = [unconfirmed, pending, interrupted, draft];
    paint({ unconfirmed, pending }, interrupted, draft);
  }
  const text = (id: string) => doc.querySelector(id)!.textContent;
  return {
    show,
    end: () => paint(null),
    ids: () => now[0].map((u) => u.inputId),
    cancelled,
    questions,
    answer(accept: boolean, meanwhile = () => {}) {
      globalThis.confirm = (question) => {
        questions.push(question!);
        meanwhile();
        return accept;
      };
    },
    click: (id: string) => doc.querySelector<HTMLButtonElement>(id)!.click(),
    hidden: (id: string) => doc.querySelector<HTMLElement>(id)!.hidden,
    focus: (id: string) => doc.querySelector<HTMLButtonElement>(id)!.focus(),
    focused: (id: string) => doc.activeElement === doc.querySelector(id),
    /** `disabled`, which drops the focus, and the state that a screen reader gets. */
    state: (id: string) => {
      const button = doc.querySelector<HTMLButtonElement>(id)!;
      return [button.disabled, button.getAttribute('aria-disabled')];
    },
    view: () => text('#kept-count') + ' ' + text('#kept-target'),
  };
}

test('a refusal that arrives before the click does not replace the edit to dismiss', () => {
  const p = open();
  p.answer(true);
  p.show([refuse(1, clear)]);
  p.show([refuse(1, clear), refuse(2, enter('K4', 7))]);
  expect(p.view()).toBe('Refused edit 1 of 2 Invoices!H4:H11');
  p.click('#dismiss');
  expect(p.cancelled).toEqual([1]);
  expect(p.questions[0]).toStartWith(
    'Dismiss refused edit 1 of 2?\n\nClear contents of Invoices!H4:H11\n\n'
  );
  expect(p.view()).toBe('Refused edit 1 of 1 Invoices!K4');
});

test('a refusal that arrives while the question is open stays', () => {
  const p = open();
  p.show([refuse(1, clear)]);
  p.answer(true, () => p.show([refuse(1, clear), refuse(2, enter('K4', 7))]));
  p.click('#dismiss');
  expect(p.cancelled).toEqual([1]);
  expect(p.ids()).toEqual([2]);
  expect(p.view()).toBe('Refused edit 1 of 1 Invoices!K4');
});

test('cancelling the question keeps both edits and the edit in view', () => {
  const p = open();
  p.show([refuse(1, clear)]);
  p.answer(false, () => p.show([refuse(1, clear), refuse(2, enter('K4', 7))]));
  p.click('#dismiss');
  expect(p.cancelled).toEqual([]);
  expect(p.ids()).toEqual([1, 2]);
  expect(p.view()).toBe('Refused edit 1 of 2 Invoices!H4:H11');
});

test('an edit that leaves while its question is open takes no other edit with it', () => {
  const p = open();
  const second = refuse(2, enter('K4', 7));
  p.show([refuse(1, clear), second]);
  p.answer(true, () => p.show([second]));
  p.click('#dismiss');
  expect(p.cancelled).toEqual([]);
  expect(p.view()).toBe('Refused edit 1 of 1 Invoices!K4');
  // The session can also end while the question is open.
  p.answer(true, () => p.end());
  p.click('#dismiss');
  expect(p.cancelled).toEqual([]);
  expect(p.hidden('#kept')).toBe(true);
});

test('after an edit leaves, the panel shows the next one, or the last one', () => {
  const p = open();
  const [a, b, c, d] = [1, 2, 3, 4].map((n) => refuse(n, enter('K' + n, n)));
  p.show([a!, b!, c!]);
  p.click('#next');
  p.answer(true);
  p.click('#dismiss');
  expect(p.view()).toBe('Refused edit 2 of 2 Invoices!K3');
  // The oldest entry leaves when the list is full: the edit in view keeps its place.
  p.show([c!, d!]);
  expect(p.view()).toBe('Refused edit 1 of 2 Invoices!K3');
  p.click('#next');
  p.show([c!]);
  expect(p.view()).toBe('Refused edit 1 of 1 Invoices!K3');
  p.show([d!]);
  expect(p.view()).toBe('Refused edit 1 of 1 Invoices!K4');
  p.click('#dismiss');
  expect(p.cancelled).toEqual([2, 4]);
  expect(p.hidden('#kept')).toBe(true);
  p.show([a!, b!]);
  expect(p.view()).toBe('Refused edit 1 of 2 Invoices!K1');
});

test('a lost connection and a replay keep the edit and the cell in view', () => {
  const p = open();
  const two = edit(
    { op: 'setCellValue', sheet: 'Invoices', ref: 'B2', value: { type: 'number', value: 1 } },
    { op: 'setCellValue', sheet: 'Invoices', ref: 'C2', value: { type: 'number', value: 2 } }
  );
  const first = refuse(1, clear);
  p.show([first], [wait(2, two)]);
  p.show([first], [wait(2, two)], true);
  expect(p.view()).toBe('Refused edit 1 of 2 Invoices!H4:H11');
  p.click('#next');
  p.click('#part');
  expect(p.view()).toBe('Unconfirmed edit 2 of 2 Invoices!C2 · Cell 2 of 2');
  expect(p.hidden('#dismiss')).toBe(true);
  // The same input gets its answer: it stays in view, now with a way to dismiss it.
  p.show([first, refuse(2, two, 'request-expired')], [wait(3, clear)], true);
  expect(p.view()).toBe('Unconfirmed edit 2 of 3 Invoices!C2 · Cell 2 of 2');
  expect(p.hidden('#dismiss')).toBe(false);
  p.answer(true);
  p.click('#dismiss');
  expect(p.cancelled).toEqual([2]);
  expect(p.questions[0]).toContain('Enter 2 values in Invoices!B2:C2');
  expect(p.questions[0]).toContain('might have applied');
  // The waiting edit is next. A confirmed replay removes it, and the older refusal returns.
  expect(p.view()).toBe('Unconfirmed edit 2 of 2 Invoices!H4:H11');
  p.show([first]);
  expect(p.view()).toBe('Refused edit 1 of 1 Invoices!H4:H11');
});

test('an empty panel starts with the edit that waits for an answer', () => {
  const p = open();
  p.show([]);
  p.show([refuse(1, clear)], [wait(2, enter('K4', 7)), wait(3, clear)], true);
  expect(p.view()).toBe('Unconfirmed edit 2 of 3 Invoices!K4');
});

test('an open draft stays in view when another edit is refused', () => {
  const p = open();
  p.show([], [], true, 'draft');
  p.show([refuse(1, clear)], [], true, 'draft and more');
  expect(p.view()).toBe('Unconfirmed edit 2 of 2 Open draft');
  expect(p.hidden('#dismiss')).toBe(true);
  p.show([refuse(1, clear)]);
  expect(p.view()).toBe('Refused edit 1 of 1 Invoices!H4:H11');
});

test('Next and Previous keep the focus at each end of the list', () => {
  const p = open();
  p.show([refuse(1, clear), refuse(2, enter('K4', 7))]);
  expect(p.state('#previous')).toEqual([false, 'true']);
  p.focus('#next');
  p.click('#next');
  expect(p.view()).toBe('Refused edit 2 of 2 Invoices!K4');
  expect(p.state('#next')).toEqual([false, 'true']);
  expect(p.focused('#next')).toBe(true);
  // Another press at the end changes nothing.
  p.click('#next');
  expect(p.view()).toBe('Refused edit 2 of 2 Invoices!K4');
  p.focus('#previous');
  p.click('#previous');
  p.click('#previous');
  expect(p.view()).toBe('Refused edit 1 of 2 Invoices!H4:H11');
  expect(p.state('#previous')).toEqual([false, 'true']);
  expect(p.state('#next')).toEqual([false, 'false']);
  expect(p.focused('#previous')).toBe(true);
  expect(p.cancelled).toEqual([]);
});
