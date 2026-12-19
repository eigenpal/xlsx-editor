// Subscription lifecycles of the core consumers of an editor instance (`subscriptions.ts`):
// `whenOpenSettles`, `followModeProp`, `watchFontErrors` and `editor.on`, which both adapters use.
// Each consumer releases its subscription when it stops, and a stopped consumer gets no
// notification (spec, "A hidden control"). A consumer that forgets its release is the injected
// fault. The adapter tests (`action-subscriptions.test.ts`) count the
// chrome of each adapter the same way.

import { afterEach, describe, expect, test } from 'bun:test';
import { createXlsxEditor } from '../../../packages/core/src/editor/create-editor.ts';
import {
  followModeProp,
  watchFontErrors,
  whenOpenSettles,
} from '../../../packages/core/src/editor/root-support.ts';
import { buildXlsx, c, row } from '../../fixtures/builder.ts';
import { createActionCollector } from './collector.ts';
import { checkReport } from './reconcile.ts';
import { substituteFont } from './test-editor.ts';
import { trackSubscriptions, UNLABELED } from './subscriptions.ts';
import { RUN } from './test-support.ts';

const workbook = buildXlsx({ sheets: [{ name: 'Data', rows: row(1, [c('A1', 1), c('B1', 2)]) }] });

let editors: ReturnType<typeof createXlsxEditor>[] = [];
afterEach(() => {
  for (const e of editors) e.destroy();
  editors = [];
});

/** A real editor with no host, and a tracker over its `subscribe`. */
async function tracked(open = true) {
  const editor = createXlsxEditor({ fonts: substituteFont() });
  editors.push(editor);
  const tracker = trackSubscriptions(editor);
  if (open) {
    const opened = await editor.load(workbook);
    if (opened.status !== 'ready')
      throw new Error(`the workbook did not open: ${opened.failure?.code}`);
  }
  return { editor, tracker };
}

describe('core consumers release their subscriptions', () => {
  test('a wait for an open that settled does not subscribe; a wait during an open releases', async () => {
    const { editor, tracker } = await tracked();
    let fired = 0;
    tracker.as('root.ready', () => whenOpenSettles(editor, () => (fired += 1)));
    expect(fired).toBe(1);
    expect(tracker.byCaller().get('root.ready')).toBeUndefined();
    const loading = editor.load(workbook);
    tracker.as('root.ready', () => whenOpenSettles(editor, () => (fired += 1)));
    await loading;
    expect(fired).toBe(2);
    expect(tracker.byCaller().get('root.ready')).toMatchObject({ added: 1, removed: 1, active: 0 });
  });

  test('the mode prop and the font report stop with their dispose functions', async () => {
    const { editor, tracker } = await tracked();
    const mode = tracker.as('root.mode', () => followModeProp(editor, () => {}));
    mode.apply('view');
    const stopFonts = tracker.as('root.fonts', () => watchFontErrors(editor, () => {}));
    mode.dispose();
    stopFonts();
    for (const caller of ['root.mode', 'root.fonts'])
      expect(tracker.byCaller().get(caller)).toMatchObject({ added: 1, active: 0 });
    // A stopped consumer gets no notification.
    const before = tracker.byCaller().get('root.mode')!.notified;
    editor.select({ row: 0, col: 1 });
    expect(tracker.byCaller().get('root.mode')!.notified).toBe(before);
  });

  test('an event handler releases on unsubscribe, and reopening adds no duplicate', async () => {
    const { editor, tracker } = await tracked();
    let calls = 0;
    for (let open = 0; open < 3; open += 1) {
      const off = tracker.as('host.events', () => editor.on('selectionChange', () => (calls += 1)));
      editor.select({ row: 0, col: open % 2 === 0 ? 1 : 0 });
      off();
      expect(tracker.byCaller().get('host.events')!.active).toBe(0);
    }
    expect(tracker.byCaller().get('host.events')).toMatchObject({ added: 3, removed: 3, peak: 1 });
    expect(calls).toBe(3);
    editor.select({ row: 0, col: 1 });
    expect(calls).toBe(3);
  });

  test('a consumer that forgets its release is detected (negative control)', async () => {
    const { editor, tracker } = await tracked();
    tracker.as('leaky.pane', () => editor.subscribe(() => {}));
    editor.select({ row: 0, col: 1 });
    expect(tracker.byCaller().get('leaky.pane')).toMatchObject({ active: 1, removed: 0 });
    expect(tracker.byCaller().get('leaky.pane')!.notified).toBeGreaterThan(0);
  });

  test('a second release is counted and changes nothing else', async () => {
    const { editor, tracker } = await tracked();
    const off = tracker.as('host.pane', () => editor.subscribe(() => {}));
    off();
    off();
    expect(tracker.byCaller().get('host.pane')).toMatchObject({
      removed: 1,
      active: 0,
      duplicateReleases: 1,
    });
  });

  test('the counts become work records, and restore puts the original method back', async () => {
    const editor = createXlsxEditor({ fonts: substituteFont() });
    editors.push(editor);
    const original = { subscribe: editor.subscribe, on: editor.on };
    const tracker = trackSubscriptions(editor);
    const off = tracker.as('host.pane', () => editor.subscribe(() => {}));
    editor.subscribe(() => {})();
    const c = createActionCollector({ run: RUN });
    const a = c.startAction('pane.open');
    const s = c.openSpan(a, { owner: 'adapter', caller: 'host.pane', phase: 'notify' });
    tracker.record(c, s);
    c.closeSpan(s);
    c.endAction(a, 'completed');
    const r = c.report();
    expect(checkReport(r)).toEqual({ ok: true, errors: [] });
    expect(r.work.map((w) => [w.read, w.counter, w.count])).toEqual([
      ['host.pane', 'subscriptions-added', 1],
      ['host.pane', 'subscriptions-active', 1],
      ['host.pane', 'notifications', 0],
    ]);
    expect(tracker.byCaller().get(UNLABELED)).toMatchObject({ added: 1, active: 0 });
    off();
    tracker.restore();
    expect(editor.subscribe).toBe(original.subscribe);
    expect(editor.on).toBe(original.on);
  });
});
