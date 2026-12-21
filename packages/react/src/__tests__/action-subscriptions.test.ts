// Subscription lifecycles of the React chrome over a host-provided editor (`subscriptions.ts`):
// mount, notification, unmount and remount of the sheet tabs, the formula bar and a
// `useEditorState` reader. An unmounted reader holds no subscription and gets no notification,
// and a remount adds no duplicate (design.md, "Work contracts": "Open and close a pane"). A
// component that subscribes without a release is the injected fault. The Vue twin is
// `packages/vue/test/action-subscriptions.test.ts`.

import { afterEach, describe, expect, test } from 'bun:test';
import { act, cleanup, render } from '@testing-library/react';
import { createElement, useEffect, type ReactNode } from 'react';
import { createXlsxEditor } from '../../../core/src/editor/create-editor.ts';
import {
  XlsxEditor,
  XlsxEditorContext,
  useEditorState,
  type XlsxEditorInstance,
} from '../index.ts';
import { buildXlsx, c, row } from '../../../../scripts/fixtures/builder.ts';
import { substituteFont } from '../../../../scripts/bench/action/test-editor.ts';
import {
  trackSubscriptions,
  type SubscriptionTracker,
} from '../../../../scripts/bench/action/subscriptions.ts';

const workbook = buildXlsx({
  sheets: [
    { name: 'First', rows: row(1, [c('A1', 1), c('B1', 2)]) },
    { name: 'Second', rows: row(1, [c('A1', 3)]) },
  ],
});

let editors: XlsxEditorInstance[] = [];
afterEach(() => {
  cleanup();
  for (const e of editors) e.destroy();
  editors = [];
});

async function tracked(): Promise<{ editor: XlsxEditorInstance; tracker: SubscriptionTracker }> {
  const editor = createXlsxEditor({ fonts: substituteFont() });
  editors.push(editor);
  const tracker = trackSubscriptions(editor);
  const opened = await editor.load(workbook);
  if (opened.status !== 'ready')
    throw new Error(`the workbook did not open: ${opened.failure?.code}`);
  return { editor, tracker };
}

const selectedRef = (s: { activeCell: { ref: string } | null }) => s.activeCell?.ref ?? '';

function RefReader(): ReactNode {
  return createElement('output', { 'data-probe': 'ref' }, useEditorState(selectedRef));
}

/** The injected fault: a pane that subscribes and never releases. */
function LeakyPane({ editor }: { editor: XlsxEditorInstance }): ReactNode {
  useEffect(() => {
    editor.subscribe(() => {});
  }, [editor]);
  return null;
}

const chrome = (editor: XlsxEditorInstance, extra: ReactNode = null) =>
  createElement(
    XlsxEditorContext.Provider,
    { value: editor },
    createElement(XlsxEditor.SheetTabs),
    createElement(XlsxEditor.FormulaBar),
    createElement(RefReader),
    extra
  );

describe('React chrome subscriptions', () => {
  test('mount, notify, unmount and remount: no subscription stays and none doubles', async () => {
    const { editor, tracker } = await tracked();
    const view = tracker.as('react.chrome', () => render(chrome(editor)));
    const mounted = tracker.byCaller().get('react.chrome')!;
    expect(mounted.active).toBeGreaterThan(0);
    act(() => void editor.select({ row: 0, col: 1 }));
    expect(view.container.querySelector('[data-probe="ref"]')!.textContent).toBe('B1');
    expect(tracker.byCaller().get('react.chrome')!.notified).toBeGreaterThan(0);

    view.unmount();
    const closed = tracker.byCaller().get('react.chrome')!;
    expect(closed.active).toBe(0);
    expect(closed.duplicateReleases).toBe(0);
    // Each listener had one live subscription, so the counts are attributable.
    expect(closed.ambiguous).toBe(false);
    // The closed chrome gets no notification.
    act(() => void editor.select({ row: 0, col: 0 }));
    expect(tracker.byCaller().get('react.chrome')!.notified).toBe(closed.notified);

    // A remount subscribes as often as the first mount did, no more.
    const again = tracker.as('react.chrome', () => render(chrome(editor)));
    expect(tracker.byCaller().get('react.chrome')!.active).toBe(mounted.active);
    again.unmount();
    expect(tracker.byCaller().get('react.chrome')).toMatchObject({
      added: 2 * mounted.added,
      active: 0,
    });
  });

  test('a pane that subscribes without a release is detected (negative control)', async () => {
    const { editor, tracker } = await tracked();
    const view = tracker.as('react.chrome', () =>
      render(chrome(editor, createElement(LeakyPane, { editor })))
    );
    view.unmount();
    expect(tracker.byCaller().get('react.chrome')!.active).toBe(1);
  });
});
