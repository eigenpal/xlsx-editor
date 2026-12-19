// Subscription lifecycles of the Vue chrome, the twin of `packages/react/src/__tests__/action-subscriptions.test.ts`: the sheet
// tabs, the formula bar and a `useEditorState` reader over a host-provided editor, through both
// paths of the adapter. With only `xlsxEditorKey` provided, each reader subscribes directly. With
// `provideXlsxEditor`, as the root does, the readers share one tick subscription. In both paths
// an unmounted tree holds no subscription and gets no notification, and a remount adds no
// duplicate. A component that subscribes without a release is the injected fault.

import { afterEach, describe, expect, test } from 'bun:test';
import type { Component } from 'vue';
import { createXlsxEditor } from '../../core/src/editor/create-editor.ts';
import type { XlsxEditorInstance } from '../src/index.ts';
import { buildXlsx, c, row } from '../../../scripts/fixtures/builder.ts';
import {
  trackSubscriptions,
  type SubscriptionTracker,
} from '../../../scripts/bench/action/subscriptions.ts';
import { substituteFont } from '../../../scripts/bench/action/test-editor.ts';

const { createApp, defineComponent, h, nextTick, provide, shallowRef } = await import('vue');
const { provideXlsxEditor } = await import('../src/context.ts');
// The composable keeps its Vue name in the adapter. Here it gets another local name, because the
// React hook lint rule reads any `use` call in a `setup` function as a React hook.
const {
  FormulaBar,
  SheetTabs,
  useEditorState: editorState,
  xlsxEditorKey,
} = await import('../src/index.ts');

const workbook = buildXlsx({
  sheets: [
    { name: 'First', rows: row(1, [c('A1', 1), c('B1', 2)]) },
    { name: 'Second', rows: row(1, [c('A1', 3)]) },
  ],
});

const cleanups: (() => void)[] = [];
afterEach(() => {
  for (const f of cleanups.splice(0)) f();
});

async function tracked(): Promise<{ editor: XlsxEditorInstance; tracker: SubscriptionTracker }> {
  const editor = createXlsxEditor({ fonts: substituteFont() });
  cleanups.push(() => editor.destroy());
  const tracker = trackSubscriptions(editor);
  const opened = await editor.load(workbook);
  if (opened.status !== 'ready')
    throw new Error(`the workbook did not open: ${opened.failure?.code}`);
  return { editor, tracker };
}

const RefReader = defineComponent({
  setup() {
    const ref = editorState((s) => s.activeCell?.ref ?? '');
    return () => h('output', { 'data-probe': 'ref' }, ref.value);
  },
});

/** The injected fault: a pane that subscribes and never releases. */
const leakyPane = (editor: XlsxEditorInstance): Component =>
  defineComponent({
    setup() {
      editor.subscribe(() => {});
      return () => null;
    },
  });

type Path = 'direct' | 'shared';

/** Mounts the chrome over `editor` through one path. Returns the host and `unmount`. */
function mountChrome(editor: XlsxEditorInstance, path: Path, extra?: Component) {
  const host = document.createElement('div');
  document.body.append(host);
  const Provider = defineComponent({
    setup(_props: Record<string, never>, { slots }: { slots: { default?: () => unknown } }) {
      if (path === 'shared') provideXlsxEditor(shallowRef(editor));
      else provide(xlsxEditorKey, shallowRef(editor));
      return () => slots.default?.();
    },
  });
  const app = createApp({
    render: () =>
      h(Provider, null, {
        default: () => [h(SheetTabs), h(FormulaBar), h(RefReader), extra ? h(extra) : null],
      }),
  });
  app.mount(host);
  let done = false;
  const unmount = () => {
    if (done) return;
    done = true;
    app.unmount();
    host.remove();
  };
  cleanups.push(unmount);
  return { host, unmount };
}

describe('Vue chrome subscriptions', () => {
  for (const path of ['direct', 'shared'] as const)
    test(`${path}: mount, notify, unmount and remount leave no subscription and no duplicate`, async () => {
      const { editor, tracker } = await tracked();
      const caller = `vue.${path}`;
      const view = tracker.as(caller, () => mountChrome(editor, path));
      const mounted = tracker.byCaller().get(caller)!;
      expect(mounted.active).toBeGreaterThan(0);
      if (path === 'shared') expect(mounted.active).toBe(1);
      editor.select({ row: 0, col: 1 });
      await nextTick();
      expect(view.host.querySelector('[data-probe="ref"]')!.textContent).toBe('B1');
      expect(tracker.byCaller().get(caller)!.notified).toBeGreaterThan(0);

      view.unmount();
      const closed = tracker.byCaller().get(caller)!;
      expect(closed.active).toBe(0);
      expect(closed.duplicateReleases).toBe(0);
      // Each listener had one live subscription, so the counts are attributable.
      expect(closed.ambiguous).toBe(false);
      editor.select({ row: 0, col: 0 });
      await nextTick();
      expect(tracker.byCaller().get(caller)!.notified).toBe(closed.notified);

      const again = tracker.as(caller, () => mountChrome(editor, path));
      expect(tracker.byCaller().get(caller)!.active).toBe(mounted.active);
      again.unmount();
      expect(tracker.byCaller().get(caller)).toMatchObject({ added: 2 * mounted.added, active: 0 });
    });

  test('a pane that subscribes without a release is detected (negative control)', async () => {
    const { editor, tracker } = await tracked();
    const view = tracker.as('vue.direct', () => mountChrome(editor, 'direct', leakyPane(editor)));
    view.unmount();
    expect(tracker.byCaller().get('vue.direct')!.active).toBe(1);
  });
});
