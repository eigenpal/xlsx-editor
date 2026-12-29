/** @jsxImportSource react */
// The caution of the status strip for a word of a typed formula that is not a name of the workbook,
// and the refusal of a criterion with no double quotes: text in a formula is a string-constant
// (ECMA-376 Part 1, 18.17.2.1). The adapter renders the notice that core gives (`statusView`) as a
// live status node that stays mounted. The user types in the formula bar and presses Enter.

import { afterEach, expect, test } from 'bun:test';
import { act, cleanup, fireEvent, render, waitFor } from '@testing-library/react';
import { buildXlsx, c, row } from '../../../../scripts/fixtures/builder.ts';
import { substituteFont } from '../../../../scripts/bench/action/test-editor.ts';
import { XlsxEditor, type XlsxEditorInstance } from '../index.ts';

afterEach(cleanup);

const BOOK = buildXlsx({
  sheets: [{ name: 'Costs', rows: row(1, [c('A1', 'Kitchen'), c('B1', 5)]) }],
  definedNames: '<definedName name="Rate">Costs!$B$1</definedName>',
});

async function open() {
  let viewer: XlsxEditorInstance | null = null;
  const view = render(
    <XlsxEditor.Root document={BOOK} fonts={substituteFont()} onReady={(v) => (viewer = v)}>
      <XlsxEditor.FormulaBar />
      <XlsxEditor.Viewport style={{ height: 400 }}>
        <XlsxEditor.Content />
        <XlsxEditor.StatusMessage />
      </XlsxEditor.Viewport>
    </XlsxEditor.Root>
  );
  await waitFor(() => expect(viewer?.snapshot().status).toBe('ready'), { timeout: 5000 });
  const bar = view.getByLabelText('Cell content') as HTMLTextAreaElement;
  const enter = (text: string) => {
    act(() => void viewer!.select({ row: 0, col: 3 }));
    bar.focus();
    act(() => void fireEvent.change(bar, { target: { value: text } }));
    act(() => void fireEvent.keyDown(bar, { key: 'Enter' }));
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
  enter('=SUMIF(A1:A5,Kitchen,B1:B5)');
  const [caution] = shown();
  expect(caution!.getAttribute('role')).toBe('status');
  expect(caution!.querySelector('.xlsx-notice-full')!.textContent).toBe(
    'The formula in D1 uses Kitchen, which is not a name in this workbook. Put text in double quotes, like "Kitchen".'
  );
  // The node was there before the text, so a screen reader announces it.
  expect(before).toContain(caution!);
  act(() => void viewer.select({ row: 0, col: 3 }));
  expect(viewer.snapshot().activeCell?.content).toBe('=SUMIF(A1:A5,Kitchen,B1:B5)');
  enter('=SUMIF(A1:A5,"Kitchen",B1:B5)');
  expect(caution!.textContent).toBe('');
});

test('a name of the workbook gives no caution', async () => {
  const { viewer, enter } = await open();
  enter('=RATE*2');
  expect(viewer.snapshot().formulaCaution).toBeNull();
});

test('a condition with no quotes stays open with the advice', async () => {
  const { view, viewer, enter } = await open();
  enter('=COUNTIF(B1:B5,>0)');
  expect(view.container.querySelector('.xlsx-refusal')!.textContent).toContain(
    'Put the condition in double quotes, such as ">0" or ">"&B2.'
  );
  expect(viewer.snapshot().editText).toBe('=COUNTIF(B1:B5,>0)');
});
