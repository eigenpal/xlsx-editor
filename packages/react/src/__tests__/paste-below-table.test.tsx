/** @jsxImportSource react */
// The notice of a paste that leaves data below a table, in the React adapter: a live status node
// that is mounted before the paste, so a screen reader announces its text. Core gives the notice
// (`paste-below-table.ts`).

import { afterEach, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { act, cleanup, render, waitFor } from '@testing-library/react';
import { buildXlsx } from '../../../../scripts/fixtures/builder.ts';
import {
  ManualScheduler,
  GEN,
  opened,
  receipt,
} from '../../../core/src/editor/connection/__tests__/harness.ts';
import { fruitWorkbook } from '../../../core/src/store/__tests__/table-edit-helpers.ts';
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

const BELOW =
  'The data that you pasted below the table Fruit (A1:B3) is not in the table. Formulas that refer to the table by name do not include that data. Check them before you use their results.';

async function open(bytes: Uint8Array) {
  const ref: { viewer: XlsxEditorInstance | null } = { viewer: null };
  const view = render(
    <XlsxEditor.Root document={bytes} fonts={FONTS} onReady={(v) => (ref.viewer = v)}>
      <XlsxEditor.Viewport style={{ height: 400 }}>
        <XlsxEditor.StatusMessage />
        <XlsxEditor.Content />
      </XlsxEditor.Viewport>
    </XlsxEditor.Root>
  );
  await waitFor(() => expect(ref.viewer?.snapshot().status).toBe('ready'), { timeout: 5000 });
  return { view, viewer: ref.viewer! };
}

/** The live status nodes of the strip, in order. */
const notices = (container: HTMLElement) =>
  [...container.querySelectorAll<HTMLElement>('.xlsx-status-strip > .xlsx-notice')].map((n) => ({
    role: n.getAttribute('role'),
    full: n.querySelector('.xlsx-notice-full')?.textContent ?? '',
  }));

test('a paste below a table fills the live notice, and undo empties it', async () => {
  const { view, viewer } = await open(buildXlsx(fruitWorkbook()));
  expect(notices(view.container)[0]).toEqual({ role: 'status', full: '' });
  act(() => void viewer.select({ row: 3, col: 0 }));
  act(() => void viewer.paste({ text: 'Plums\t4\nFigs\t6' }));
  expect(notices(view.container)[0]).toEqual({ role: 'status', full: BELOW });
  act(() => void viewer.undo());
  expect(notices(view.container)[0]).toEqual({ role: 'status', full: '' });
});

test('a second batch fills the live notice with words that differ, so they are announced', async () => {
  const { view, viewer } = await open(buildXlsx(fruitWorkbook()));
  const paste = (row: number, text: string) =>
    act(() => {
      viewer.select({ row, col: 0 });
      viewer.paste({ text });
    });
  paste(3, 'Plums\t4');
  const first = notices(view.container)[0]!.full;
  paste(4, 'Figs\t6');
  const second = notices(view.container)[0]!.full;
  expect(first).toBe(BELOW);
  expect(second.trim()).toBe(BELOW);
  expect(second).not.toBe(first);
  // The redo of each batch fills it again, after both were undone.
  act(() => void viewer.undo());
  act(() => void viewer.undo());
  expect(notices(view.container)[0]!.full).toBe('');
  act(() => void viewer.redo());
  expect(notices(view.container)[0]!.full.trim()).toBe(BELOW);
  act(() => void viewer.redo());
  expect(notices(view.container)[0]!.full.trim()).toBe(BELOW);
});

test('a paste below the table shows all three warnings in order, also after a redo', async () => {
  const { view, viewer } = await open(buildXlsx(fruitWorkbook()));
  const texts = () =>
    notices(view.container)
      .map((n) => n.full.trim())
      .filter(Boolean);
  // The paste warnings come first. The formula result warning follows them.
  const stale = expect.stringContaining('Formula results can be out of date');
  const warnings = [BELOW, expect.stringContaining('B4 holds text, not a number'), stale];
  // What the screen shows beside the notice of the table.
  const short = () =>
    [...view.container.querySelectorAll('.xlsx-notice[data-short] .xlsx-notice-brief')].map(
      (n) => n.textContent
    )[0];
  act(() => void viewer.select({ row: 3, col: 0 }));
  act(() => void viewer.paste({ text: 'Plums\t1,2\nFigs\t2,5' }));
  expect(texts()).toEqual(warnings);
  expect(short()).toBe('B4 holds text, not a number. 1 other cell needs a check.');
  act(() => void viewer.undo());
  expect(texts()).toEqual([stale]);
  act(() => void viewer.redo());
  expect(texts()).toEqual(warnings);
});

test('a connected paste fills the notice with its receipt, and a refused one never does', async () => {
  const { view, viewer } = await open(buildXlsx(fruitWorkbook()));
  let sent = 0;
  const r = connectEditor(viewer, {
    transport: {
      send: (m) => {
        if (m.kind === 'command') sent = m.requestId;
      },
    },
    scheduler: new ManualScheduler(),
  });
  if (!r.ok) throw new Error(r.code);
  const { connection } = r;
  const text = () => notices(view.container).find((n) => n.full.includes('Fruit'))?.full;
  const paste = () =>
    act(() => {
      viewer.select({ row: 3, col: 0 });
      viewer.paste({ text: 'Plums\t4' });
    });
  act(() => connection.receive(opened(1)));
  paste();
  expect(text()).toBeUndefined();
  act(() =>
    connection.receive({
      kind: 'refused',
      generation: GEN,
      requestId: sent,
      code: 'store-refused',
      revision: 1,
    })
  );
  expect(connection.state().pending).toHaveLength(0);
  expect(text()).toBeUndefined();
  paste();
  expect(text()).toBeUndefined();
  act(() => connection.receive(receipt(sent, 1)));
  expect(text()).toBe(BELOW);
  // The instructions of an offline session show in full, and the paste shows its short text.
  act(() => connection.channelDown());
  const shown = [...view.container.querySelectorAll('.xlsx-notice:not(:empty)')].map((n) => [
    n.hasAttribute('data-short'),
    n.querySelector('.xlsx-notice-full')!.textContent,
  ]);
  expect(shown).toEqual([
    [false, 'The editor is offline. Review unconfirmed edits when it reconnects.'],
    [true, BELOW],
  ]);
});
