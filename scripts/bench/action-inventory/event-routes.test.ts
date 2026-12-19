// Event routes over generated trees: pointer gestures, clipboard events, input method
// composition, close and dispose paths, and the save key listener. Each case reads real syntax
// forms of the editor and adapters, with negative controls, fingerprint changes, the unresolved
// listener gap, and the evidence round trip through `parseEvidence` and `compareCoverage`.

import { describe, expect, test } from 'bun:test';

import { compareCoverage } from './coverage.ts';
import { parseEvidence, subjectIdOk } from './evidence.ts';
import { buildInventory } from './inventory.ts';
import { safeDigest, safeId, sha256 } from './redact.ts';
import { memoryTree } from './source-tree.ts';
import { BASE, full, inventoryOf, READERS } from './test-fixtures.ts';
import { EVIDENCE_SCHEMA, type Inventory, type RouteEntry } from './types.ts';

const NOW = '2026-01-01';
const SURFACE = 'packages/core/src/editor/surface.ts';
const CLIP = 'packages/core/src/editor/clip-events.ts';
const CELL = 'packages/core/src/editor/cell-box.ts';
const PAGE = 'packages/core/src/editor/page.ts';
const SAVE = 'packages/core/src/editor/save-key.ts';
const PICTURES = 'packages/core/src/output/pictures.ts';
const RUNTIME = 'packages/editor-api/src/runtime/runtime.ts';
const R_TABS = 'packages/react/src/Tabs.tsx';
const V_TABS = 'packages/vue/src/Tabs.tsx';
const R_ROOT = 'packages/react/src/Root.tsx';
const V_ROOT = 'packages/vue/src/Root.ts';
const R_PARTS = 'packages/react/src/parts.tsx';
const V_PARTS = 'packages/vue/src/parts.tsx';

/** Event binding sites in the shapes that the editor and the adapters use. */
const EVENTS: Readonly<Record<string, string>> = {
  'packages/core/src/index.ts': `${BASE['packages/core/src/index.ts']}export * from './editor/save-key.ts';\nexport * from './editor/focus.ts';\n`,
  [CLIP]: `
function write(e: ClipboardEvent, run: () => void): void { run(); e.preventDefault(); }
export function clipboardHandlers(host: { copy(): void; cut(): void; paste(t: string): void }) {
  return {
    onCopy: (e: ClipboardEvent) => write(e, () => host.copy()),
    onCut: (e: ClipboardEvent) => write(e, () => host.cut()),
    onPaste: (e: ClipboardEvent) => host.paste(e.clipboardData?.getData('text') ?? ''),
  };
}
`,
  [SURFACE]: `
import { clipboardHandlers } from './clip-events.ts';
function listener(cleanups: (() => void)[]) {
  return (target: EventTarget, type: string, fn: (e: any) => void, opts?: AddEventListenerOptions) => {
    target.addEventListener(type, fn, opts);
    cleanups.push(() => target.removeEventListener(type, fn, opts));
  };
}
export function copyThroughGrid(editor: unknown, kind: string): void {}
export function bindSurface(cleanups: (() => void)[], els: { stage: HTMLElement; scroller: HTMLElement }, s: any): void {
  const on = listener(cleanups);
  const clip = clipboardHandlers(s.editor);
  on(els.scroller, 'copy', clip.onCopy);
  on(els.scroller, 'cut', clip.onCut);
  on(els.scroller, 'paste', clip.onPaste);
  on(els.stage, 'pointermove', (e) => s.pointer.move(e));
  on(els.scroller, 'wheel', (e) => s.onWheel(e), { passive: false });
  on(els.stage, 'dblclick', (e) => {
    if (s.pointer.fit(e)) { e.preventDefault(); return; }
    s.beginEdit(undefined, 'edit');
  });
  on(els.scroller, 'compositionstart', (e) => {
    if (e.target === els.scroller) s.beginEdit('', 'enter');
  });
  on(els.scroller, 'keydown', (e) => s.key(e));
  els.stage.removeEventListener('pointerdown', s.down);
  copyThroughGrid(s.editor, 'copy');
}
`,
  [CELL]: `
export class CellBox {
  #parts: string[] = [];
  constructor(input: HTMLElement, hooks: { change(v: boolean): void; compose(v: boolean): void }) {
    const on = (type: string, fn: (e: Event) => void) => input.addEventListener(type, fn);
    on('compositionstart', () => hooks.compose(true));
    on('compositionend', () => { hooks.compose(false); });
    on('pointerdown', (e) => e.stopPropagation());
  }
  close(): void { this.#hide(); }
  #hide(): void { this.release(); }
  release(): void { this.#parts = []; }
  dispose(): void { this.close(); }
  static close(): void {}
  open(at: number): void {}
}
export class Reader {
  close(frame: number): boolean { return frame > 0; }
}
`,
  [PAGE]: `
export function hostTimers(win: Window, stop: () => void): () => void {
  const onHide = () => stop();
  win.addEventListener('pagehide', onHide);
  return () => win.removeEventListener('pagehide', onHide);
}
`,
  [SAVE]: `
const HANDLED = new WeakSet<Event>();
export function listenSaveKey(el: HTMLElement, save: () => void): () => void {
  const doc = el.ownerDocument;
  const onKey = (e: KeyboardEvent) => {
    if (!(e.metaKey || e.ctrlKey) || e.altKey || e.shiftKey) return;
    if (e.key.toLowerCase() !== 's') return;
    const target = e.target as Node | null;
    if (!target || !el.contains(target)) return;
    if (HANDLED.has(e)) return;
    HANDLED.add(e);
    e.preventDefault();
    save();
  };
  doc.addEventListener('keydown', onKey, true);
  return () => doc.removeEventListener('keydown', onKey, true);
}
export function listenEscape(el: HTMLElement, close: () => void): () => void {
  const onKey = (e: KeyboardEvent) => {
    if (e.key === 'Escape') return;
    close();
  };
  el.addEventListener('keydown', onKey);
  return () => el.removeEventListener('keydown', onKey);
}
`,
  [PICTURES]: `
export function createPictureStore() {
  const states = new Map<string, { close(): void }>();
  return {
    dispose() { for (const s of states.values()) s.close(); states.clear(); },
    close: (why: string) => undefined,
  };
}
`,
  [RUNTIME]: `
export function createRuntime(host: { dispose(): void }) {
  let disposed = false;
  return { dispose() { disposed = true; host.dispose(); } };
}
`,
  'packages/core/src/editor/focus.ts': `
export function keepGridFocus(e: MouseEvent): void { e.preventDefault(); }
export function listenSaveKeyAlias(): void {}
`,
  [R_TABS]: `
import { keepGridFocus } from '@xlsx-editor.dev/core';
export function Tabs(props: { rename(): void; menu(x: number): void; compose(v: boolean): void }) {
  return (
    <div className="xlsx-sheet-bar main" onMouseDown={keepGridFocus}>
      <button onDoubleClick={() => props.rename()} onContextMenu={(e) => { e.preventDefault(); props.menu(e.clientX); }} />
      <input onCompositionStart={() => props.compose(true)} onMouseDownCapture={keepGridFocus} />
    </div>
  );
}
`,
  [V_TABS]: `
import { defineComponent } from 'vue';
import { keepGridFocus } from '@xlsx-editor.dev/core';
export const Tabs = defineComponent({
  setup(props: { rename(): void; menu(x: number): void; compose(v: boolean): void }) {
    return () => (
      <div class="xlsx-sheet-bar main" onMousedown={keepGridFocus}>
        <button onDblclick={() => props.rename()} onContextmenu={(e: MouseEvent) => { e.preventDefault(); props.menu(e.clientX); }} />
        <input onCompositionstart={() => props.compose(true)} onMousedownCapture={keepGridFocus} />
      </div>
    );
  },
});
`,
  [R_PARTS]: `
import { keepGridFocus } from '@xlsx-editor.dev/core';
export function slotAttributes(title: string) {
  return { title, onMouseDown: keepGridFocus, onClose: { type: Function } };
}
`,
  [V_PARTS]: `
import { keepGridFocus } from '@xlsx-editor.dev/core';
export function slotAttributes(title: string, onClick: () => void) {
  return { title, onMousedown: keepGridFocus, onClick };
}
`,
  [R_ROOT]: `
import { useEffect, useLayoutEffect } from 'react';
import { listenSaveKey } from '@xlsx-editor.dev/core';
export function Root(props: { editor: { destroy(): void; on(t: string, f: () => void): () => void; detach(): void }; el: HTMLElement; field: { focus(): void } }) {
  useEffect(() => {
    const off = props.editor.on('change', () => undefined);
    return () => { off(); props.editor.destroy(); };
  }, []);
  useEffect(() => listenSaveKey(props.el, () => undefined), []);
  useEffect(() => props.field.focus(), []);
  useLayoutEffect(() => {
    if (!props.el) return undefined;
    return props.editor.on('change', () => undefined);
  }, []);
  return null;
}
`,
  [V_ROOT]: `
import { onUnmounted, onScopeDispose, watch } from 'vue';
import { listenSaveKey } from '@xlsx-editor.dev/core';
function onBeforeUnmount(f: () => void): void { f(); }
export function setupRoot(editor: { destroy(): void }, el: () => HTMLElement | null) {
  onUnmounted(() => { editor.destroy(); });
  onScopeDispose(() => editor.destroy());
  onBeforeUnmount(() => editor.destroy());
  watch(el, (node, _old, onCleanup) => {
    if (node) onCleanup(listenSaveKey(node, () => undefined));
  });
}
`,
};

function build(label: string, changes: Readonly<Record<string, string>> = {}): Inventory {
  return buildInventory(memoryTree(label, { ...BASE, ...EVENTS, ...changes }), {
    readers: READERS,
  });
}

const inv = build('events');
const byId = new Map(inv.routes.map((r) => [r.id, r]));
const route = (id: string): RouteEntry => {
  const r = byId.get(id);
  if (!r) throw new Error(`no route ${id}`);
  return r;
};
const idsOf = (source: RouteEntry['source']): string[] =>
  inv.routes.filter((r) => r.source === source).map((r) => r.id);

describe('listeners', () => {
  test('a listener helper binds clipboard events to the members of a handler table', () => {
    expect(idsOf('clipboard')).toEqual([
      'clipboard:core/bindSurface:copy@els.scroller>clipboardHandlers().onCopy',
      'clipboard:core/bindSurface:cut@els.scroller>clipboardHandlers().onCut',
      'clipboard:core/bindSurface:paste@els.scroller>clipboardHandlers().onPaste',
    ]);
    const copy = route('clipboard:core/bindSurface:copy@els.scroller>clipboardHandlers().onCopy');
    expect(copy.owner).toBe(`${SURFACE}#bindSurface`);
    expect(copy.handlers).toEqual([
      `${CLIP}#clipboardHandlers`,
      `${CLIP}#write`,
      `${SURFACE}#bindSurface`,
    ]);
    expect(copy.binding).toBe('copy@els.scroller');
    expect(copy.context).toBe('core/bindSurface');
    expect(copy.adapters).toEqual(['react', 'vue']);
    expect(copy.states).toEqual(['editable', 'read-only']);
  });

  test('pointer gestures keep their target, options and single call', () => {
    expect(route('pointer:core/bindSurface:pointermove@els.stage>s.pointer.move(_)').action).toBe(
      's.pointer.move(_)'
    );
    const wheel = route('pointer:core/bindSurface:wheel@els.scroller?nonpassive>s.onWheel(_)');
    expect(wheel.when).toEqual(['nonpassive']);
    const dbl = route('pointer:core/bindSurface:dblclick@els.stage>inline');
    expect(dbl.action).toBe('inline(s.beginEdit,s.pointer.fit)');
  });

  test('a two-argument helper and a constructor bind composition and pointer events', () => {
    expect(idsOf('composition')).toContain(
      'composition:core/CellBox.constructor:compositionstart@_>hooks.compose(true)'
    );
    expect(idsOf('composition')).toContain(
      'composition:core/CellBox.constructor:compositionend@_>hooks.compose(false)'
    );
    expect(idsOf('composition')).toContain(
      'composition:core/bindSurface:compositionstart@els.scroller>inline'
    );
    expect(byId.has('pointer:core/CellBox.constructor:pointerdown@_>event.stopPropagation()')).toBe(
      true
    );
  });

  test('a page close listener is a lifecycle route that names its local handler', () => {
    const hide = route('lifecycle:core/hostTimers:pagehide@win>onHide');
    expect(hide.states).toEqual(['active', 'disposed']);
  });

  test('negative controls: other events, removals and event names passed as data', () => {
    const all = inv.routes.map((r) => r.id).join('\n');
    expect(all).not.toContain('keydown@els.scroller');
    expect(all).not.toContain('pointerdown@els.stage');
    expect(all).not.toContain('copyThroughGrid');
    // A key event of a listener stays with the key handlers.
    expect(inv.routes.some((r) => r.source !== 'key' && r.binding.startsWith('keydown'))).toBe(
      false
    );
  });

  test('a listener with no literal event type is a gap for a runtime probe, never a route', () => {
    expect(
      inv.dynamic.filter((d) => d.form === 'unresolved-event-binding').map((d) => d.id)
    ).toEqual([
      `dynamic:${CELL}#CellBox.constructor:unresolved-event-binding:1`,
      `dynamic:${SURFACE}#listener:unresolved-event-binding:1`,
    ]);
    // The key binding gap keeps its own numbering.
    expect(inv.dynamic.map((d) => d.id)).toContain(
      'dynamic:packages/core/src/editor/grid-keys.ts#handleKey:unresolved-key-binding:1'
    );
  });
});

describe('adapter bindings', () => {
  test('React and Vue spellings give the same event, target and options', () => {
    for (const [pkg, ctx] of [
      ['react', 'react/Tabs'],
      ['vue', 'vue/Tabs'],
    ] as const) {
      const ids = inv.routes.filter((r) => r.context === ctx).map((r) => r.id);
      expect(ids).toEqual(
        [
          `pointer:${ctx}:mousedown@div.xlsx-sheet-bar>keepGridFocus`,
          `pointer:${ctx}:dblclick@button>props.rename()`,
          `pointer:${ctx}:contextmenu@button>inline`,
          `composition:${ctx}:compositionstart@input>props.compose(true)`,
          `pointer:${ctx}:mousedown@input?capture>keepGridFocus`,
        ].sort()
      );
      const focus = route(`pointer:${ctx}:mousedown@div.xlsx-sheet-bar>keepGridFocus`);
      expect(focus.adapters).toEqual([pkg]);
      expect(focus.handlers).toContain('packages/core/src/editor/focus.ts#keepGridFocus');
    }
  });

  test('an adapter prop bag binds its handler; a prop declaration and core tables do not', () => {
    expect(byId.has('pointer:react/slotAttributes:mousedown@props>keepGridFocus')).toBe(true);
    expect(byId.has('pointer:vue/slotAttributes:mousedown@props>keepGridFocus')).toBe(true);
    expect(byId.has('pointer:vue/slotAttributes:click@props>onClick')).toBe(true);
    expect(inv.routes.some((r) => r.id.includes('onClose'))).toBe(false);
    // `onCopy` in the core handler table is bound by the listener, not by itself.
    expect(inv.routes.some((r) => r.context === 'core/clipboardHandlers')).toBe(false);
  });
});

describe('close and dispose paths', () => {
  test('a class close or dispose method reaches the members it calls through this', () => {
    const close = route('lifecycle:core/CellBox:close>CellBox.close');
    expect(close.owner).toBe(`${CELL}#CellBox.close`);
    expect(close.handlers).toEqual([
      `${CELL}#CellBox.#hide`,
      `${CELL}#CellBox.close`,
      `${CELL}#CellBox.release`,
    ]);
    expect(close.adapters).toEqual(['react', 'vue']);
    expect(route('lifecycle:core/CellBox:dispose>CellBox.dispose').handlers).toContain(
      `${CELL}#CellBox.release`
    );
  });

  test('negative controls: a close with arguments, a static close and a non-lifecycle method', () => {
    const ids = idsOf('lifecycle').join('\n');
    expect(ids).not.toContain('Reader');
    expect(ids).not.toContain('CellBox:open');
    expect(
      idsOf('lifecycle').filter((id) => id.startsWith('lifecycle:core/CellBox:close'))
    ).toHaveLength(1);
  });

  test('object dispose methods run in their own runtime', () => {
    const pictures = route('lifecycle:core/createPictureStore:dispose@object>inline');
    expect(pictures.adapters).toEqual(['core']);
    expect(idsOf('lifecycle').some((id) => id.includes('createPictureStore:close'))).toBe(false);
    const runtime = route('lifecycle:editor-api/createRuntime:dispose@object>inline');
    expect(runtime.action).toBe('inline(host.dispose)');
    expect(runtime.adapters).toEqual(['server', 'browser']);
  });

  test('React effect cleanups: returned functions and stop functions, not plain calls', () => {
    expect(idsOf('lifecycle').filter((id) => id.startsWith('lifecycle:react/'))).toEqual([
      'lifecycle:react/Root:useEffect@cleanup>inline',
      'lifecycle:react/Root:useEffect@cleanup>returns:listenSaveKey',
      'lifecycle:react/Root:useLayoutEffect@cleanup>returns:props.editor.on',
    ]);
    expect(route('lifecycle:react/Root:useEffect@cleanup>inline').action).toBe(
      'inline(off,props.editor.destroy)'
    );
    expect(
      route('lifecycle:react/Root:useEffect@cleanup>returns:listenSaveKey').handlers
    ).toContain(`${SAVE}#listenSaveKey`);
  });

  test('Vue teardown hooks imported from vue and watcher cleanups; a local namesake is none', () => {
    expect(idsOf('lifecycle').filter((id) => id.startsWith('lifecycle:vue/'))).toEqual([
      'lifecycle:vue/setupRoot:onCleanup@watch>returns:listenSaveKey',
      'lifecycle:vue/setupRoot:onScopeDispose@scope>editor.destroy()',
      'lifecycle:vue/setupRoot:onUnmounted@scope>editor.destroy()',
    ]);
  });
});

describe('the save key listener', () => {
  test('a guard clause listener binds its key to the callback of the listen function', () => {
    const save = route('key:core/listenSaveKey:Mod+S>listenSaveKey.save()');
    expect(save.source).toBe('key');
    expect(save.context).toBe('core/listenSaveKey');
    expect(save.binding).toBe('Mod+S');
    expect(save.action).toBe('listenSaveKey.save()');
    expect(save.when).toEqual([]);
    expect(save.owner).toBe(`${SAVE}#listenSaveKey`);
    expect(save.adapters).toEqual(['react', 'vue']);
    // The mark of a taken key is bookkeeping, not an action.
    expect(inv.routes.some((r) => r.action.includes('HANDLED'))).toBe(false);
    expect(inv.dynamic.some((d) => d.site === `${SAVE}#listenSaveKey`)).toBe(false);
  });

  test('negative control: a guard clause that only excludes a key leaves the rule unresolved', () => {
    expect(inv.routes.some((r) => r.context === 'core/listenEscape')).toBe(false);
    expect(inv.dynamic.map((d) => d.id)).toContain(
      `dynamic:${SAVE}#listenEscape:unresolved-key-binding:1`
    );
  });

  test('a changed save guard changes the fingerprint; a comment does not', () => {
    const before = route('key:core/listenSaveKey:Mod+S>listenSaveKey.save()').fingerprint;
    const commented = build('comment', {
      [SAVE]: EVENTS[SAVE]!.replace('    save();', '    // Save once.\n    save();'),
    });
    expect(
      commented.routes.find((r) => r.id === 'key:core/listenSaveKey:Mod+S>listenSaveKey.save()')
        ?.fingerprint
    ).toBe(before);
    const changed = build('guard', {
      [SAVE]: EVENTS[SAVE]!.replace(
        'if (HANDLED.has(e)) return;',
        'if (HANDLED.has(e) || e.repeat) return;'
      ),
    });
    const after = changed.routes.find(
      (r) => r.id === 'key:core/listenSaveKey:Mod+S>listenSaveKey.save()'
    );
    expect(after?.fingerprint).toBeDefined();
    expect(after?.fingerprint).not.toBe(before);
  });
});

describe('identities and fingerprints', () => {
  test('event sites add routes and keep every existing route ID and fingerprint', () => {
    const base = inventoryOf('base');
    for (const r of base.routes) expect(byId.get(r.id)?.fingerprint).toBe(r.fingerprint);
    for (const c of base.consumers)
      expect(inv.consumers.find((x) => x.id === c.id)?.fingerprint).toBe(c.fingerprint);
  });

  test('every event route ID passes the evidence grammar and every fingerprint is a digest', () => {
    const events = inv.routes.filter((r) =>
      ['pointer', 'clipboard', 'composition', 'lifecycle'].includes(r.source)
    );
    expect(events.length).toBeGreaterThan(30);
    for (const r of events) {
      expect(safeId(r.id)).toBe(true);
      expect(subjectIdOk('route', r.id)).toBe(true);
      expect(safeDigest(r.fingerprint) && r.fingerprint.length === 64).toBe(true);
      expect(r.handlers).toContain(r.owner);
    }
  });

  test('a changed handler body changes its routes only; a change elsewhere in the unit does not', () => {
    const helper = build('helper', {
      [CLIP]: EVENTS[CLIP]!.replace('run(); e.preventDefault();', 'e.preventDefault(); run();'),
    });
    const fp = (i: Inventory, id: string) => i.routes.find((r) => r.id === id)?.fingerprint;
    const copy = 'clipboard:core/bindSurface:copy@els.scroller>clipboardHandlers().onCopy';
    const move = 'pointer:core/bindSurface:pointermove@els.stage>s.pointer.move(_)';
    expect(fp(helper, copy)).not.toBe(fp(inv, copy));
    expect(fp(helper, move)).toBe(fp(inv, move));
    const unit = build('unit', {
      [SURFACE]: EVENTS[SURFACE]!.replace(
        "copyThroughGrid(s.editor, 'copy');",
        "copyThroughGrid(s.editor, 'cut');"
      ),
    });
    expect(fp(unit, copy)).toBe(fp(inv, copy));
    expect(fp(unit, move)).toBe(fp(inv, move));
    const local = build('local', {
      [PAGE]: EVENTS[PAGE]!.replace(
        'const onHide = () => stop();',
        'const onHide = () => { stop(); stop(); };'
      ),
    });
    const hide = 'lifecycle:core/hostTimers:pagehide@win>onHide';
    expect(fp(local, hide)).not.toBe(fp(inv, hide));
    const method = build('method', {
      [CELL]: EVENTS[CELL]!.replace(
        'release(): void { this.#parts = []; }',
        'release(): void { this.#parts.length = 0; }'
      ),
    });
    expect(fp(method, 'lifecycle:core/CellBox:close>CellBox.close')).not.toBe(
      fp(inv, 'lifecycle:core/CellBox:close>CellBox.close')
    );
  });
});

describe('evidence for event routes', () => {
  const subjects = [
    'clipboard:core/bindSurface:paste@els.scroller>clipboardHandlers().onPaste',
    'pointer:react/Tabs:dblclick@button>props.rename()',
    'pointer:vue/Tabs:dblclick@button>props.rename()',
    'composition:core/bindSurface:compositionstart@els.scroller>inline',
    'lifecycle:core/CellBox:dispose>CellBox.dispose',
    'lifecycle:editor-api/createRuntime:dispose@object>inline',
    'key:core/listenSaveKey:Mod+S>listenSaveKey.save()',
  ];

  test('records of each event source parse from JSON and verify their routes', () => {
    const records = subjects.flatMap((id) => full(inv, id, 'events.case'));
    const parsed = parseEvidence(JSON.parse(JSON.stringify({ schema: EVIDENCE_SCHEMA, records })));
    expect(parsed.ok).toBe(true);
    if (!parsed.ok) return;
    expect(parsed.records).toHaveLength(records.length);
    const report = compareCoverage({ head: inv, evidence: parsed.records, now: NOW });
    for (const id of subjects)
      expect(report.subjects.find((s) => s.id === id)?.status).toBe('verified');
    const pasted = report.subjects.find((s) => s.id === subjects[0]);
    expect(pasted?.owner).toBe(`${SURFACE}#bindSurface`);
  });

  test('a lifecycle record needs the active and disposed states', () => {
    const id = 'lifecycle:core/CellBox:dispose>CellBox.dispose';
    const only = full(inv, id).filter((r) => r.state === 'active');
    const report = compareCoverage({ head: inv, evidence: only, now: NOW });
    const s = report.subjects.find((x) => x.id === id);
    expect(s?.status).toBe('incomplete');
    expect(s?.missing).toEqual(['react/disposed', 'vue/disposed']);
  });

  test('an unknown route source, a when token list with `&` and a stale fingerprint', () => {
    const [good] = full(inv, subjects[0]!);
    const bad = { ...good!, subject: { kind: 'route', id: 'gesture:core/bindSurface:x>y' } };
    expect(parseEvidence({ schema: EVIDENCE_SCHEMA, records: [bad] }).ok).toBe(false);
    expect(
      subjectIdOk('route', 'key:react/NameBox/onKeyDown:Enter?compare&expr>editor.focus()')
    ).toBe(true);
    const stale = { ...good!, fingerprint: sha256('older') };
    const report = compareCoverage({ head: inv, evidence: [stale], now: NOW });
    expect(report.subjects.find((s) => s.id === subjects[0])?.status).not.toBe('verified');
  });
});
