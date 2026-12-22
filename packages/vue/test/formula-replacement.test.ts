// The notice of the status strip for a value that replaced a formula in a calculated column of a
// table: the adapter renders the notice that core gives (`statusView`) as a live status
// node that stays mounted. The workbook is the table preview workbook of
// `scripts/fixtures/table-cases.ts`, whose column `Total` (D2:D5) is a calculated column
// (`x:calculatedColumnFormula`, `CT_TableFormula`, ECMA-376 Part 1, 18.5.1.1).
// The Vue twin of the React adapter's `formula-replacement.test.tsx`: Vue renders in the next
// microtask, so a step waits for `nextTick` before it reads the DOM.

import { afterEach, expect, test } from 'bun:test';
import { waitFor } from '@testing-library/react';
import { h, nextTick } from 'vue';
import { buildXlsx } from '../../../scripts/fixtures/builder.ts';
import { tablePreviewWorkbook } from '../../../scripts/fixtures/table-cases.ts';
import { connectEditor } from '@xlsx-editor.dev/core/editor';
import {
  opened,
  GEN2,
  ManualScheduler,
  receipt,
} from '../../core/src/editor/connection/__tests__/harness.ts';
import {
  StatusMessage,
  XlsxEditorContent,
  XlsxEditorRoot,
  XlsxEditorViewport,
  type XlsxEditorInstance,
} from '../src/index.ts';
import { FONTS, mount, unmountAll } from './mount.ts';

afterEach(unmountAll);

const TEXT =
  'The value in D3 replaced a formula in the calculated column Total. This cell no longer updates when other cells change. Undo restores the formula.';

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

/** The live status node of the notice: the only node of the strip with sentences of its own. */
const nodeOf = (container: HTMLElement) =>
  container.querySelector<HTMLElement>('.xlsx-status-strip > .xlsx-notice[aria-atomic="false"]')!;
const notice = (container: HTMLElement) => {
  const node = nodeOf(container);
  return {
    role: node.getAttribute('role'),
    short: node.hasAttribute('data-short'),
    full: node.querySelector('.xlsx-notice-full')?.textContent ?? '',
  };
};

test('a value over a calculated column formula shows a live notice, and undo clears it', async () => {
  const { view, viewer } = await open(buildXlsx(tablePreviewWorkbook()));
  expect(notice(view.container)).toEqual({ role: 'status', short: false, full: '' });
  const node = nodeOf(view.container);
  viewer.enterValue('3.22', { row: 2, col: 3 });
  await nextTick();
  expect(notice(view.container)).toEqual({ role: 'status', short: false, full: TEXT });
  // The same node took the text, so a screen reader announces it.
  expect(nodeOf(view.container)).toBe(node);
  viewer.undo();
  await nextTick();
  expect(notice(view.container).full).toBe('');
  viewer.redo();
  await nextTick();
  expect(notice(view.container).full).toBe(TEXT);
});

/** The shown notices of the strip, in order: the visible form and the live sentences. */
const shown = (container: HTMLElement) =>
  [...container.querySelectorAll<HTMLElement>('.xlsx-status-strip > .xlsx-notice:not(:empty)')].map(
    (n) => ({
      node: n,
      short: n.hasAttribute('data-short'),
      full: n.querySelector('.xlsx-notice-full')!.textContent!,
    })
  );

const [MAIN, UNDO] = [TEXT.slice(0, TEXT.indexOf(' Undo ')), TEXT.slice(TEXT.indexOf(' Undo '))];

/** Open the workbook, connect it, and confirm a value over the formula of D3. */
async function connected() {
  const { view, viewer } = await open(buildXlsx(tablePreviewWorkbook()));
  const result = connectEditor(viewer, {
    transport: { send: () => {} },
    scheduler: new ManualScheduler(),
  });
  if (!result.ok) throw new Error(result.code);
  const { connection } = result;
  connection.receive(opened(1));
  await nextTick();
  viewer.enterValue('3.22', { row: 2, col: 3 });
  await nextTick();
  connection.receive(receipt(1, 1));
  await nextTick();
  return { view, viewer, connection };
}

test('a later edit that waits takes only the sentence about Undo from the live node', async () => {
  const { view, viewer } = await connected();
  const node = nodeOf(view.container);
  // Not atomic: a screen reader does not read the first sentence again when the second one goes.
  expect(node.getAttribute('aria-atomic')).toBe('false');
  const sentences = [...node.querySelectorAll('.xlsx-notice-full > span')];
  expect(sentences.map((s) => s.textContent)).toEqual([MAIN, UNDO]);
  viewer.enterValue('4', { row: 2, col: 1 });
  await nextTick();
  const left = [...node.querySelectorAll('.xlsx-notice-full > span')];
  expect(left).toHaveLength(1);
  expect(left[0]).toBe(sentences[0]!);
  expect(sentences[0]!.textContent).toBe(MAIN);
});

test('offline shows first and in full, and the reconnect offers Undo again', async () => {
  const { view, connection } = await connected();
  connection.channelDown();
  await nextTick();
  const [lost, replaced] = shown(view.container);
  expect(lost).toMatchObject({
    short: false,
    full: 'The editor is offline. Review unconfirmed edits when it reconnects.',
  });
  expect(replaced).toMatchObject({ short: true, full: MAIN });
  connection.channelUp();
  connection.receive(opened(2, 1, [{ requestId: 1, baseRevision: 1 }]));
  await nextTick();
  expect(nodeOf(view.container)).toBe(replaced!.node);
  expect(notice(view.container)).toMatchObject({ short: false, full: TEXT });
});

for (const [state, message, text] of [
  [
    'access that ended',
    { kind: 'denied', code: 'revoked' },
    'The session lost access to this workbook. Keep your unconfirmed edits.',
  ],
  [
    'another generation',
    opened(2, 0, [], GEN2),
    'The editor cannot confirm the workbook revision. Reconnect before you save.',
  ],
] as const)
  test(`${state} shows first and in full, before the notice with no undo`, async () => {
    const { view, viewer, connection } = await connected();
    const nodes = () => [...view.container.querySelectorAll('.xlsx-status-strip > .xlsx-notice')];
    const before = nodes();
    expect(notice(view.container)).toMatchObject({ short: false, full: TEXT });
    connection.channelDown();
    connection.channelUp();
    connection.receive(message);
    await nextTick();
    const [lost, replaced] = shown(view.container);
    expect(lost).toMatchObject({ short: false, full: text });
    expect(replaced).toMatchObject({ short: true, full: MAIN });
    // The live nodes were mounted before the message, and none moved.
    expect(nodes().map((n) => before.indexOf(n))).toEqual(before.map((_, i) => i));
    expect(viewer.snapshot().formulaReplacement?.canUndo).toBe(false);
  });
