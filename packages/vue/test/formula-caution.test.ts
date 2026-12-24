// The caution of the status strip for a word of a typed formula that is not a name of the workbook,
// and the refusal of a criterion with no double quotes: text in a formula is a string-constant
// (ECMA-376 Part 1, 18.17.2.1). The adapter renders the notice that core gives (`statusView`) as a
// live status node that stays mounted. The user types in the formula bar and presses Enter.
// This adapter renders in the next microtask. Wait for `nextTick` before reading the DOM.

import { afterEach, expect, test } from 'bun:test';
import { fireEvent, waitFor } from '@testing-library/react';
import { h, nextTick } from 'vue';
import { buildXlsx, c, row } from '../../../scripts/fixtures/builder.ts';
import {
  FormulaBar,
  StatusMessage,
  XlsxEditorContent,
  XlsxEditorRoot,
  XlsxEditorViewport,
  type XlsxEditorInstance,
} from '../src/index.ts';
import { FONTS, mount, unmountAll } from './mount.ts';

afterEach(unmountAll);

const BOOK = buildXlsx({
  sheets: [{ name: 'Costs', rows: row(1, [c('A1', 'Kitchen'), c('B1', 5)]) }],
  definedNames: '<definedName name="Rate">Costs!$B$1</definedName>',
});

async function open() {
  let viewer: XlsxEditorInstance | null = null;
  const view = mount(() =>
    h(
      XlsxEditorRoot,
      { document: BOOK, fonts: FONTS, onReady: (v: XlsxEditorInstance) => (viewer = v) },
      {
        default: () => [
          h(FormulaBar),
          h(XlsxEditorViewport, { style: { height: '400px' } }, () => [
            h(XlsxEditorContent),
            h(StatusMessage),
          ]),
        ],
      }
    )
  );
  await waitFor(() => expect(viewer?.snapshot().status).toBe('ready'), { timeout: 5000 });
  await nextTick();
  const bar = view.getByLabelText('Cell content') as HTMLTextAreaElement;
  const enter = async (text: string) => {
    viewer!.select({ row: 0, col: 3 });
    await nextTick();
    bar.focus();
    bar.value = text;
    fireEvent.input(bar);
    await nextTick();
    fireEvent.keyDown(bar, { key: 'Enter' });
    await nextTick();
  };
  const nodes = () => [
    ...view.container.querySelectorAll<HTMLElement>('.xlsx-status-strip > .xlsx-notice'),
  ];
  const shown = () => nodes().filter((n) => n.textContent !== '');
  return { view, viewer: viewer!, enter, nodes, shown };
}

test('an unknown word shows a live caution, the formula stays, and the correction ends it', async () => {
  const { viewer, enter, nodes, shown } = await open();
  const before = nodes();
  await enter('=SUMIF(A1:A5,Kitchen,B1:B5)');
  const [caution] = shown();
  expect(caution!.getAttribute('role')).toBe('status');
  expect(caution!.querySelector('.xlsx-notice-full')!.textContent).toBe(
    'The formula in D1 uses Kitchen, which is not a name in this workbook. Put text in double quotes, like "Kitchen".'
  );
  // The node was there before the text, so a screen reader announces it.
  expect(before).toContain(caution!);
  viewer.select({ row: 0, col: 3 });
  await nextTick();
  expect(viewer.snapshot().activeCell?.content).toBe('=SUMIF(A1:A5,Kitchen,B1:B5)');
  await enter('=SUMIF(A1:A5,"Kitchen",B1:B5)');
  expect(caution!.textContent).toBe('');
});

test('a name of the workbook gives no caution', async () => {
  const { viewer, enter } = await open();
  await enter('=RATE*2');
  expect(viewer.snapshot().formulaCaution).toBeNull();
});

test('a condition with no quotes stays open with the advice', async () => {
  const { view, viewer, enter } = await open();
  await enter('=COUNTIF(B1:B5,>0)');
  expect(view.container.querySelector('.xlsx-refusal')!.textContent).toContain(
    'Put the condition in double quotes, such as ">0" or ">"&B2.'
  );
  expect(viewer.snapshot().editText).toBe('=COUNTIF(B1:B5,>0)');
});
