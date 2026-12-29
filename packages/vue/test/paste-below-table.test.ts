// The notice of a paste that leaves data below a table, in the Vue adapter: a live status node
// that is mounted before the paste, so a screen reader announces its text. Core gives the notice
// (`paste-below-table.ts`).

import { afterEach, expect, test } from 'bun:test';
import { waitFor } from '@testing-library/react';
import { h, nextTick } from 'vue';
import { buildXlsx } from '../../../scripts/fixtures/builder.ts';
import {
  ManualScheduler,
  GEN,
  opened,
  receipt,
} from '../../core/src/editor/connection/__tests__/harness.ts';
import { fruitWorkbook } from '../../core/src/store/__tests__/table-edit-helpers.ts';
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

const BELOW =
  'The data that you pasted below the table Fruit (A1:B3) is not in the table. Formulas that refer to the table by name do not include that data. Check them before you use their results.';

async function open(bytes: Uint8Array) {
  let viewer: XlsxEditorInstance | null = null;
  const view = mount(() =>
    h(
      XlsxEditorRoot,
      { document: bytes, fonts: FONTS, onReady: (v: XlsxEditorInstance) => (viewer = v) },
      {
        default: () =>
          h(XlsxEditorViewport, { style: { height: '400px' } }, () => [
            h(StatusMessage),
            h(XlsxEditorContent),
          ]),
      }
    )
  );
  await waitFor(() => expect(viewer?.snapshot().status).toBe('ready'), { timeout: 5000 });
  await nextTick();
  return { view, viewer: viewer! };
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
  viewer.select({ row: 3, col: 0 });
  viewer.paste({ text: 'Plums\t4\nFigs\t6' });
  await nextTick();
  expect(notices(view.container)[0]).toEqual({ role: 'status', full: BELOW });
  viewer.undo();
  await nextTick();
  expect(notices(view.container)[0]).toEqual({ role: 'status', full: '' });
});

test('a second batch fills the live notice with words that differ, so they are announced', async () => {
  const { view, viewer } = await open(buildXlsx(fruitWorkbook()));
  const paste = async (row: number, text: string) => {
    viewer.select({ row, col: 0 });
    viewer.paste({ text });
    await nextTick();
  };
  await paste(3, 'Plums\t4');
  const first = notices(view.container)[0]!.full;
  await paste(4, 'Figs\t6');
  const second = notices(view.container)[0]!.full;
  expect(first).toBe(BELOW);
  expect(second.trim()).toBe(BELOW);
  expect(second).not.toBe(first);
  // The redo of each batch fills it again, after both were undone.
  viewer.undo();
  viewer.undo();
  await nextTick();
  expect(notices(view.container)[0]!.full).toBe('');
  viewer.redo();
  await nextTick();
  expect(notices(view.container)[0]!.full.trim()).toBe(BELOW);
  viewer.redo();
  await nextTick();
  expect(notices(view.container)[0]!.full.trim()).toBe(BELOW);
});

test('a paste below the table shows all three warnings in order, also after a redo', async () => {
  const { view, viewer } = await open(buildXlsx(fruitWorkbook()));
  const texts = async () => {
    await nextTick();
    return notices(view.container)
      .map((n) => n.full.trim())
      .filter(Boolean);
  };
  // The paste warnings come first. The formula result warning follows them.
  const stale = expect.stringContaining('Formula results can be out of date');
  const warnings = [BELOW, expect.stringContaining('B4 holds text, not a number'), stale];
  // What the screen shows beside the notice of the table.
  const short = () =>
    [...view.container.querySelectorAll('.xlsx-notice[data-short] .xlsx-notice-brief')].map(
      (n) => n.textContent
    )[0];
  viewer.select({ row: 3, col: 0 });
  viewer.paste({ text: 'Plums\t1,2\nFigs\t2,5' });
  expect(await texts()).toEqual(warnings);
  expect(short()).toBe('B4 holds text, not a number. 1 other cell needs a check.');
  viewer.undo();
  expect(await texts()).toEqual([stale]);
  viewer.redo();
  expect(await texts()).toEqual(warnings);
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
  const paste = async () => {
    viewer.select({ row: 3, col: 0 });
    viewer.paste({ text: 'Plums\t4' });
    await nextTick();
  };
  connection.receive(opened(1));
  await paste();
  expect(text()).toBeUndefined();
  connection.receive({
    kind: 'refused',
    generation: GEN,
    requestId: sent,
    code: 'store-refused',
    revision: 1,
  });
  await nextTick();
  expect(connection.state().pending).toHaveLength(0);
  expect(text()).toBeUndefined();
  await paste();
  expect(text()).toBeUndefined();
  connection.receive(receipt(sent, 1));
  await nextTick();
  expect(text()).toBe(BELOW);
  // The instructions of an offline session show in full, and the paste shows its short text.
  connection.channelDown();
  await nextTick();
  const shown = [...view.container.querySelectorAll('.xlsx-notice:not(:empty)')].map((n) => [
    n.hasAttribute('data-short'),
    n.querySelector('.xlsx-notice-full')!.textContent,
  ]);
  expect(shown).toEqual([
    [false, 'The editor is offline. Review unconfirmed edits when it reconnects.'],
    [true, BELOW],
  ]);
});
