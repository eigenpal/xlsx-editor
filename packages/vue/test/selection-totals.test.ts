// The selection totals of the footer: the adapter renders the totals that core gives
// (`selectionTotalsView`) as one live status node. It shows the sum, the average, and the count of
// the visible numbers, or the reason that they are withheld. It takes no focus and no keyboard
// from the grid. The workbook is synthetic.
// The Vue twin of the React adapter's `selection-totals.test.tsx`: Vue renders in the next
// microtask, so a step waits for `nextTick` before it reads the DOM.

import { afterEach, describe, expect, test } from 'bun:test';
import { createEvent, fireEvent, waitFor } from '@testing-library/react';
import { defineComponent, h, nextTick } from 'vue';
import { connectEditor, type ClientMessage } from '@xlsx-editor.dev/core/editor';
import { buildXlsx, c, row } from '../../../scripts/fixtures/builder.ts';
import {
  GEN,
  ManualScheduler,
  opened,
  page,
} from '../../core/src/editor/connection/__tests__/harness.ts';
import {
  SelectionTotals,
  XlsxEditor,
  XlsxEditorContent,
  XlsxEditorRoot,
  XlsxEditorViewport,
  useChromeTranslate,
  type XlsxEditorInstance,
} from '../src/index.ts';
import { FONTS, mount, unmountAll } from './mount.ts';

afterEach(unmountAll);

/** Waste amounts by row: one text, one hidden row, and the cost of each amount as a formula. */
const waste = buildXlsx({
  sheets: [
    {
      name: 'Waste',
      rows:
        row(1, [c('A1', 'Waste kg'), c('B1', 'Cost')]) +
        row(2, [c('A2', 0.25), c('B2', 2, { f: 'A2*8' })]) +
        row(3, [c('A3', 100), c('B3', 800, { f: 'A3*8' })], 'hidden="1"') +
        row(4, [c('A4', 3.5), c('B4', 28, { f: 'A4*8' })]) +
        row(5, [c('A5', 'n/a')]),
    },
    { name: 'Notes', rows: row(1, [c('A1', 'two')]) },
  ],
});

const at = (r: number, col: number) => ({ row: r, col });

async function open() {
  let editor: XlsxEditorInstance | null = null;
  const view = mount(() =>
    h(XlsxEditor, {
      document: waste,
      fonts: FONTS,
      onReady: (e: XlsxEditorInstance) => (editor = e),
    })
  );
  await waitFor(() => expect(editor?.snapshot().status).toBe('ready'), { timeout: 5000 });
  await nextTick();
  const node = view.getByRole('status', { name: 'Selection totals' });
  return { node, editor: editor! };
}

/** The text of the totals after the next render. */
async function shown(node: HTMLElement): Promise<string | null> {
  await nextTick();
  return node.textContent;
}

describe('the selection totals of the Vue adapter', () => {
  test('they follow the selection and leave out text and hidden rows', async () => {
    const { node, editor } = await open();
    // The empty node is mounted from the start, so a screen reader announces the first totals.
    expect(node.textContent).toBe('');
    expect(node.hasAttribute('title')).toBe(false);
    editor.select(at(0, 0), at(4, 0));
    expect(await shown(node)).toBe('Sum 3.75Average 1.875Count 2');
    expect(node.getAttribute('title')).toContain('visible numbers');
    editor.select(at(1, 0));
    expect(await shown(node)).toBe('');
    editor.select(at(0, 0), at(4, 0));
    editor.setActiveSheet(1);
    expect(await shown(node)).toBe('');
  });

  test('a formula result that can be out of date gives the reason, not a total', async () => {
    const { node, editor } = await open();
    editor.select(at(1, 1), at(3, 1));
    expect(await shown(node)).toBe('Sum 30Average 15Count 2');
    editor.enterValue('1', at(1, 0));
    editor.select(at(1, 1), at(3, 1));
    expect(await shown(node)).toBe('No totals. A selected formula result can be out of date.');
    expect(node.hasAttribute('title')).toBe(false);
  });

  test('a connected session says that results are not loaded or not available, then shows the totals', async () => {
    const { node, editor } = await open();
    const views: Extract<ClientMessage, { kind: 'view' }>[] = [];
    const connected = connectEditor(editor, {
      transport: { send: (m) => void (m.kind === 'view' && views.push(m)) },
      scheduler: new ManualScheduler(),
    });
    if (!connected.ok) throw new Error(connected.code);
    const { connection } = connected;
    const cost = (r: number, text: string) =>
      ({ row: r, col: 1, text, valueKind: 'number', state: 'current' }) as const;
    /** Load rows 1 to `rows` of the two columns, with the results of `cells`. */
    const load = (rows: number, cells: ReturnType<typeof cost>[]) => {
      const range = { top: 0, left: 0, bottom: rows - 1, right: 1 };
      expect(connection.setView('Waste', range).ok).toBe(true);
      connection.receive(page(views.at(-1)!.viewId, 1, 1, 0, true, cells));
    };
    connection.receive(opened(1));
    connection.receive({
      kind: 'calculation',
      generation: GEN,
      revision: 1,
      runId: 1,
      state: 'current',
    });
    editor.select(at(1, 1), at(3, 1));
    load(2, [cost(1, '3')]);
    expect(await shown(node)).toBe(
      'No totals. Some results are not loaded. Wait, or select fewer cells.'
    );
    expect(node.hasAttribute('title')).toBe(false);
    load(5, [cost(1, '3')]);
    expect(await shown(node)).toBe('No totals. Some selected results are not available.');
    load(5, [cost(1, '3'), cost(3, '4.5')]);
    expect(await shown(node)).toBe('Sum 7.5Average 3.75Count 2');
    // Net and tax, less the gross amount: two calculated results that balance.
    const net = 4745.81 / 1.23;
    load(5, [cost(1, String(net - 4745.81)), cost(3, String(4745.81 - net))]);
    expect(await shown(node)).toBe('Sum 0Average 0Count 2');
    const share = 3881.84 / 3;
    load(5, [cost(1, String(share * 2)), cost(3, String(share - 3881.84))]);
    expect(await shown(node)).toBe('Sum 0Average 0Count 2');
    // A large result keeps its difference from the paid amount.
    load(5, [cost(1, '123456789.03125'), cost(3, '-123456789')]);
    expect(await shown(node)).toBe('Sum 0.03125Average 0.015625Count 2');
    expect(node.querySelector('.xlsx-selection-totals-note')).toBeNull();
    // A difference that can be only a rounding error has the mark. The live node explains it in
    // visible text after the count, with no tooltip and nothing to focus or press.
    load(5, [cost(1, '10000000000.000002'), cost(3, '-10000000000')]);
    expect(await shown(node)).toBe(
      'Sum ≈ 1.90735E-06Average ≈ 9.53674E-07Count 2' +
        '≈ can include a rounding error. Check the amounts.'
    );
    expect(node.lastElementChild!.className).toBe('xlsx-selection-totals-note');
    expect(node.getAttribute('title')).not.toContain('≈');
    expect(node.querySelector('button, input, a, [tabindex], [aria-hidden]')).toBeNull();
  });

  test('amounts that balance show a zero sum', async () => {
    const { node, editor } = await open();
    editor.enterValue('4.35', at(5, 0));
    editor.enterValue('0.1', at(6, 0));
    editor.enterValue('-4.45', at(7, 0));
    editor.select(at(5, 0), at(7, 0));
    expect(await shown(node)).toBe('Sum 0Average 0Count 3');
  });

  test('with no workbook, the part renders nothing', () => {
    const view = mount(() => h(XlsxEditor, { fonts: FONTS }));
    expect(view.container.querySelector('.xlsx-selection-totals')).toBeNull();
  });

  test('a press keeps the focus where it is, and nothing in the node takes focus', async () => {
    const { node, editor } = await open();
    editor.select(at(1, 0), at(3, 0));
    await nextTick();
    const press = createEvent.mouseDown(node);
    fireEvent(node, press);
    expect(press.defaultPrevented).toBe(true);
    expect(node.matches('[tabindex]')).toBe(false);
    expect(node.querySelector('button, input, a, [tabindex]')).toBeNull();
  });

  test('`t` relabels the totals of a composed footer', async () => {
    const overrides = new Map([
      ['selectionTotals.label', 'Summen'],
      ['selectionTotals.sum', 'Summe'],
    ]);
    const Footer = defineComponent({
      setup() {
        const t = useChromeTranslate(overrides);
        return () => h(SelectionTotals, { t: t.value });
      },
    });
    let editor: XlsxEditorInstance | null = null;
    const view = mount(() =>
      h(
        XlsxEditorRoot,
        { document: waste, fonts: FONTS, onReady: (e: XlsxEditorInstance) => (editor = e) },
        { default: () => h(XlsxEditorViewport, null, () => [h(XlsxEditorContent), h(Footer)]) }
      )
    );
    await waitFor(() => expect(editor?.snapshot().status).toBe('ready'), { timeout: 5000 });
    editor!.select(at(1, 0), at(3, 0));
    await nextTick();
    expect(view.getByRole('status', { name: 'Summen' }).textContent).toBe(
      'Summe 3.75Average 1.875Count 2'
    );
  });
});
