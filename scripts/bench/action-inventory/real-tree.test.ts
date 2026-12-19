// The inventory of this checkout: the discovery finds the real toolbar, menu and keyboard
// routes and the adapter consumers, completes, and stays fast. A key route of a history step
// keeps the outer modifier of its binding helper: `historyShortcutOf` returns early without
// Control or Command, so its undo and redo keys need `Mod` (regression). The save key listener
// of `listenSaveKey`, the grid gestures, the clipboard and composition events and the close and
// dispose paths are routes of their own, in both adapters.

import { describe, expect, test } from 'bun:test';
import { join } from 'node:path';

import { subjectIdOk } from './evidence.ts';
import { buildInventory } from './inventory.ts';
import { workingTree } from './source-tree.ts';

const ROOT = join(import.meta.dir, '../../..');
const started = performance.now();
const inv = buildInventory(workingTree(ROOT));
const elapsed = performance.now() - started;
const routes = new Map(inv.routes.map((r) => [r.id, r]));

describe('the inventory of this checkout', () => {
  test('completes within the time budget of the edit loop', () => {
    expect(inv.complete).toBe(true);
    expect(inv.skipped).toEqual([]);
    expect(elapsed).toBeLessThan(10_000);
  });

  test('finds toolbar, menu and keyboard routes of the same command separately', () => {
    expect(routes.get('toolbar:font.bold')?.handlers).toContain(
      'packages/core/src/editor/toolbar-commands.ts#runSlot'
    );
    expect(routes.get('menu:CHROME_MENUS/format:font.bold')?.binding).toBe('Mod+B');
    expect(routes.get('key:core/handleGridKey:Mod+B>host.toggleFormat(bold)')?.adapters).toEqual([
      'react',
      'vue',
    ]);
  });

  test('history keys keep the outer modifier of the binding helper', () => {
    for (const id of [
      'key:core/handleGridKey:Mod+Z>host.undo()',
      'key:core/handleGridKey:Mod+Shift+Z>host.redo()',
      'key:core/handleGridKey:Mod+Y>host.redo()',
    ])
      expect(routes.has(id)).toBe(true);
    const history = inv.routes.filter(
      (r) => r.source === 'key' && /\b(undo|redo)\b/.test(r.action)
    );
    expect(history.length).toBeGreaterThanOrEqual(9);
    for (const r of history) expect(r.binding.startsWith('Mod+')).toBe(true);
    expect(routes.has('key:core/handleGridKey:Z>host.undo()')).toBe(false);
    expect(routes.has('key:core/handleGridKey:Shift+Z>host.redo()')).toBe(false);
  });

  test('finds adapter consumers of core selectors and their subscriptions', () => {
    for (const adapter of ['react', 'vue']) {
      const hook = inv.consumers.find(
        (c) =>
          c.id ===
          `consumer:packages/${adapter}/src/useEditorCommand.ts#useEditorCommand:editor.toolbarCommandState:1`
      );
      expect(hook?.via).toEqual(['packages/core/src/editor/chrome-status.ts#editorCommandSlice']);
      expect(hook?.states).toEqual(['active', 'inactive']);
      const sub = inv.consumers.find(
        (c) =>
          c.id === `consumer:packages/${adapter}/src/context.ts#useEditorState:editor.subscribe:1`
      );
      expect(sub?.states).toEqual(['active', 'inactive', 'reopened', 'disposed']);
    }
  });

  test('every registered reader target exists', () => {
    expect(inv.readers.filter((r) => !r.found).map((r) => r.id)).toEqual([]);
  });
});

const EDITOR = 'packages/core/src/editor';
const route = (id: string) => {
  const r = routes.get(id);
  if (!r) throw new Error(`no route ${id}`);
  return r;
};

describe('the event routes of this checkout', () => {
  test('the save key listener dispatches the save callback of `listenSaveKey`', () => {
    const save = route('key:core/listenSaveKey:Mod+S>listenSaveKey.save()');
    expect(save.context).toBe('core/listenSaveKey');
    expect(save.binding).toBe('Mod+S');
    expect(save.action).toBe('listenSaveKey.save()');
    expect(save.when).toEqual([]);
    expect(save.owner).toBe(`${EDITOR}/toolbar-layout.ts#listenSaveKey`);
    expect(save.adapters).toEqual(['react', 'vue']);
    expect(inv.routes.filter((r) => r.context === 'core/listenSaveKey')).toHaveLength(1);
    expect(inv.dynamic.some((d) => d.site === `${EDITOR}/toolbar-layout.ts#listenSaveKey`)).toBe(
      false
    );
    // Each adapter's toolbar and menu bar listen, and their save callback runs `file.save`.
    for (const id of [
      'lifecycle:react/XlsxEditorToolbarRoot:useEffect@cleanup>returns:listenSaveKey',
      'lifecycle:react/XlsxEditorMenuRoot:useEffect@cleanup>returns:listenSaveKey',
      'lifecycle:vue/XlsxEditorToolbarRoot:onCleanup@watch>returns:listenSaveKey',
      'lifecycle:vue/XlsxEditorMenuRoot:onCleanup@watch>returns:listenSaveKey',
    ])
      expect(route(id).handlers).toEqual(
        expect.arrayContaining([
          `${EDITOR}/toolbar-layout.ts#listenSaveKey`,
          `${EDITOR}/toolbar-commands.ts#runToolbarCommand`,
        ])
      );
  });

  test('the grid surface binds its pointer gestures, clipboard and composition events', () => {
    for (const id of [
      'pointer:core/bindEntry:pointerdown@els.stage>press(_)',
      'pointer:core/bindEntry:pointerup@els.stage>press(_)',
      'pointer:core/bindSurface:pointermove@els.stage>s.pointer.move(_)',
      'pointer:core/bindSurface:pointercancel@els.stage>s.pointer.cancel(_)',
      'pointer:core/bindSurface:dblclick@els.stage>inline',
      'pointer:core/bindSurface:wheel@els.scroller?nonpassive>s.onWheel(_)',
      'pointer:core/bindGridContextMenu:contextmenu@els.stage>inline',
      'composition:core/bindSurface:compositionstart@els.scroller>inline',
    ])
      expect(route(id).adapters).toEqual(['react', 'vue']);
    for (const kind of ['Copy', 'Cut', 'Paste']) {
      const r = route(
        `clipboard:core/bindSurface:${kind.toLowerCase()}@els.scroller>clipboardHandlers().on${kind}`
      );
      expect(r.owner).toBe(`${EDITOR}/surface-render.ts#bindSurface`);
      expect(r.handlers).toContain(`${EDITOR}/clipboard-events.ts#clipboardHandlers`);
      expect(r.states).toEqual(['editable', 'read-only']);
    }
    expect(inv.routes.filter((r) => r.source === 'clipboard')).toHaveLength(3);
    expect(routes.has('composition:core/CellEditor.constructor:compositionstart@_>inline')).toBe(
      true
    );
  });

  test('React and Vue bind the same sheet tab gestures and formula bar composition', () => {
    for (const [pkg, tabs, bar] of [
      ['react', 'SheetTabsPart', 'FormulaBarPart'],
      ['vue', 'SheetTabs', 'FormulaBar'],
    ] as const) {
      for (const id of [
        `pointer:${pkg}/${tabs}:dblclick@button>inline`,
        `pointer:${pkg}/${tabs}:contextmenu@button>inline`,
        `composition:${pkg}/${bar}:compositionstart@textarea.xlsx-cell-content>inline`,
        `composition:${pkg}/${bar}:compositionend@textarea.xlsx-cell-content>endComposition(_)`,
      ])
        expect(route(id).adapters).toEqual([pkg]);
    }
  });

  test('close and destroy paths of the editor and of both adapter roots', () => {
    const destroy = route('lifecycle:core/Editor:destroy>Editor.destroy');
    expect(destroy.handlers).toEqual(
      expect.arrayContaining([
        `${EDITOR}/xlsx-editor.ts#Editor.detach`,
        `${EDITOR}/xlsx-editor.ts#Editor.release`,
      ])
    );
    expect(destroy.states).toEqual(['active', 'disposed']);
    expect(route('lifecycle:core/Editor:close>Editor.close').handlers).toContain(
      `${EDITOR}/xlsx-editor.ts#Editor.release`
    );
    expect(routes.has('lifecycle:core/CellEditor:dispose>CellEditor.dispose')).toBe(true);
    expect(routes.has('lifecycle:core/hostTimers:pagehide@win>onHide')).toBe(true);
    expect(route('lifecycle:vue/XlsxEditorRoot:onUnmounted@scope>inline').adapters).toEqual([
      'vue',
    ]);
    expect(
      inv.routes.some((r) => r.id.startsWith('lifecycle:react/XlsxEditorRoot:useEffect@cleanup>'))
    ).toBe(true);
    expect(route('lifecycle:editor-api/createRuntime:dispose@object>inline').adapters).toEqual([
      'server',
      'browser',
    ]);
  });

  test('a listener with no literal event type is a dynamic site', () => {
    expect(inv.dynamic.map((d) => d.id)).toContain(
      'dynamic:packages/core/src/editor/grid-surface.ts#listener:unresolved-event-binding:1'
    );
  });

  test('every event route parses as evidence and names an analyzed owner', () => {
    const events = inv.routes.filter((r) =>
      ['pointer', 'clipboard', 'composition', 'lifecycle'].includes(r.source)
    );
    expect(events.length).toBeGreaterThan(150);
    for (const pkg of ['core', 'react', 'vue'])
      expect(events.some((r) => r.context.startsWith(`${pkg}/`))).toBe(true);
    for (const r of events) {
      expect(subjectIdOk('route', r.id)).toBe(true);
      expect(r.handlers).toContain(r.owner);
      expect(r.fingerprint).toMatch(/^[0-9a-f]{64}$/);
    }
    for (const r of inv.routes) expect(subjectIdOk('route', r.id)).toBe(true);
  });
});
