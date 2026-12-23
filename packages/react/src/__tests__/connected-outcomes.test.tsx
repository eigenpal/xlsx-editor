/** @jsxImportSource react */
// The notice of an edit that the server did not apply, in the React adapter: a live status node
// that is mounted with the session, so a screen reader announces its text. It takes no focus and
// it stays through later edits. Core gives the notice (`connected-outcomes.ts`).

import { afterEach, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { act, cleanup, render, waitFor } from '@testing-library/react';
import { buildXlsx, c, row } from '../../../../scripts/fixtures/builder.ts';
import {
  GEN,
  ManualScheduler,
  opened,
  receipt,
} from '../../../core/src/editor/connection/__tests__/harness.ts';
import { connectEditor } from '@xlsx-editor.dev/core/editor';
import { XlsxEditor, type FontSource, type XlsxEditorInstance } from '../index.ts';

const fontsDir = join(
  dirname(
    Bun.resolveSync('@docx-editor.dev/fonts/package.json', join(import.meta.dir, '../../../core'))
  ),
  'assets'
);
const FONTS: FontSource[] = [
  {
    family: 'Carlito',
    bold: false,
    italic: false,
    bytes: new Uint8Array(readFileSync(join(fontsDir, 'Carlito-Regular.ttf'))),
    origin: 'substitute',
  },
];

afterEach(cleanup);

const A4 =
  'The server did not apply your edit to A4 on the sheet Items. The cell keeps its confirmed value. Check your changes and the workbook before you try again.';

test('a refused edit stays in its live notice while the user types on', async () => {
  const ref: { viewer: XlsxEditorInstance | null } = { viewer: null };
  const book = buildXlsx({ sheets: [{ name: 'Items', rows: row(1, [c('A1', 2)]) }] });
  const { container } = render(
    <XlsxEditor.Root document={book} fonts={FONTS} onReady={(v) => (ref.viewer = v)}>
      <XlsxEditor.Viewport style={{ height: 400 }}>
        <XlsxEditor.StatusMessage />
        <XlsxEditor.Content />
      </XlsxEditor.Viewport>
    </XlsxEditor.Root>
  );
  await waitFor(() => expect(ref.viewer?.snapshot().status).toBe('ready'), { timeout: 5000 });
  const viewer = ref.viewer!;
  let sent = 0;
  const r = connectEditor(viewer, {
    transport: { send: (m) => void (m.kind === 'command' && (sent = m.requestId)) },
    scheduler: new ManualScheduler(),
  });
  if (!r.ok) throw new Error(r.code);
  const { connection } = r;
  const enter = (at: number, text = '4') =>
    act(() => void viewer.enterValue(text, { row: at, col: 0 }));
  act(() => connection.receive(opened(1)));
  // The node is there, empty, before the refusal.
  const node = container.querySelector<HTMLElement>('.xlsx-status-strip > .xlsx-notice')!;
  expect([node.getAttribute('role'), node.textContent]).toEqual(['status', '']);
  enter(3);
  enter(4);
  // The user types the next value while the refusal arrives.
  act(() => void viewer.select({ row: 5, col: 0 }));
  act(() => void viewer.beginEdit('7'));
  const focus = container.ownerDocument.activeElement;
  act(() =>
    connection.receive({
      kind: 'refused',
      generation: GEN,
      requestId: sent,
      code: 'store-refused',
      revision: 1,
    })
  );
  const text = () => node.querySelector('.xlsx-notice-full')?.textContent ?? '';
  expect(text()).toBe(A4);
  expect(node.dataset.tone).toBe('error');
  expect(container.ownerDocument.activeElement).toBe(focus);
  expect(viewer.snapshot().editText).toBe('7');
  act(() => void viewer.commitEdit());
  act(() => connection.receive(receipt(1, 1)));
  act(() => connection.receive(receipt(2, 2)));
  expect(connection.state().pending).toHaveLength(0);
  expect(text()).toBe(A4);
  expect(node.isConnected).toBe(true);
  // The host removes the edit after the user reviewed it.
  act(() => void connection.cancel(connection.state().unconfirmed[0]!.inputId));
  expect(text()).toBe('');
  expect(node.isConnected).toBe(true);
});
