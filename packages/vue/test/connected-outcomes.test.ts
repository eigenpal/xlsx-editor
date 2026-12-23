// The notice of an edit that the server did not apply, in the Vue adapter: a live status node
// that is mounted with the session, so a screen reader announces its text. It takes no focus and
// it stays through later edits. Core gives the notice (`connected-outcomes.ts`).

import { afterEach, expect, test } from 'bun:test';
import { waitFor } from '@testing-library/react';
import { h, nextTick } from 'vue';
import { buildXlsx, c, row } from '../../../scripts/fixtures/builder.ts';
import {
  GEN,
  ManualScheduler,
  opened,
  receipt,
} from '../../core/src/editor/connection/__tests__/harness.ts';
import { connectEditor } from '@xlsx-editor.dev/core/editor';
import {
  StatusMessage,
  XlsxEditorContent,
  XlsxEditorRoot,
  XlsxEditorViewport,
  type XlsxEditorInstance,
} from '../src/index.ts';
import { FONTS, mount, unmountAll } from './mount.ts';

afterEach(unmountAll);

const A4 =
  'The server did not apply your edit to A4 on the sheet Items. The cell keeps its confirmed value. Check your changes and the workbook before you try again.';

test('a refused edit stays in its live notice while the user types on', async () => {
  let ready: XlsxEditorInstance | null = null;
  const book = buildXlsx({ sheets: [{ name: 'Items', rows: row(1, [c('A1', 2)]) }] });
  const { container } = mount(() =>
    h(
      XlsxEditorRoot,
      { document: book, fonts: FONTS, onReady: (v: XlsxEditorInstance) => (ready = v) },
      {
        default: () =>
          h(XlsxEditorViewport, { style: { height: '400px' } }, () => [
            h(StatusMessage),
            h(XlsxEditorContent),
          ]),
      }
    )
  );
  await waitFor(() => expect(ready?.snapshot().status).toBe('ready'), { timeout: 5000 });
  const viewer = ready! as XlsxEditorInstance;
  let sent = 0;
  const r = connectEditor(viewer, {
    transport: { send: (m) => void (m.kind === 'command' && (sent = m.requestId)) },
    scheduler: new ManualScheduler(),
  });
  if (!r.ok) throw new Error(r.code);
  const { connection } = r;
  connection.receive(opened(1));
  await nextTick();
  // The node is there, empty, before the refusal.
  const node = container.querySelector<HTMLElement>('.xlsx-status-strip > .xlsx-notice')!;
  expect([node.getAttribute('role'), node.textContent]).toEqual(['status', '']);
  viewer.enterValue('4', { row: 3, col: 0 });
  viewer.enterValue('4', { row: 4, col: 0 });
  // The user types the next value while the refusal arrives.
  viewer.select({ row: 5, col: 0 });
  viewer.beginEdit('7');
  await nextTick();
  const focus = container.ownerDocument.activeElement;
  connection.receive({
    kind: 'refused',
    generation: GEN,
    requestId: sent,
    code: 'store-refused',
    revision: 1,
  });
  await nextTick();
  const text = () => node.querySelector('.xlsx-notice-full')?.textContent ?? '';
  expect(text()).toBe(A4);
  expect(node.dataset.tone).toBe('error');
  expect(container.ownerDocument.activeElement).toBe(focus);
  expect(viewer.snapshot().editText).toBe('7');
  viewer.commitEdit();
  connection.receive(receipt(1, 1));
  connection.receive(receipt(2, 2));
  await nextTick();
  expect(connection.state().pending).toHaveLength(0);
  expect(text()).toBe(A4);
  expect(node.isConnected).toBe(true);
  // The host removes the edit after the user reviewed it.
  connection.cancel(connection.state().unconfirmed[0]!.inputId);
  await nextTick();
  expect(text()).toBe('');
  expect(node.isConnected).toBe(true);
});
