// Generated source trees and evidence for the action inventory tests. Each tree is a small
// synthetic package layout; nothing here reads the repository.

import { buildInventory } from './inventory.ts';
import { sha256 } from './redact.ts';
import { memoryTree } from './source-tree.ts';
import type {
  Adapter,
  Inventory,
  OutcomeEvidence,
  ReaderSpec,
  SubjectKind,
  SubjectState,
} from './types.ts';

export const READERS: readonly ReaderSpec[] = [
  {
    id: 'store.index',
    target: 'packages/core/src/store/index-read.ts#readIndex',
    owner: 'store',
    kind: 'read',
  },
  {
    id: 'store.unused',
    target: 'packages/core/src/store/index-read.ts#unusedRead',
    owner: 'store',
    kind: 'read',
  },
  { id: 'editor.subscribe', target: '.subscribe', owner: 'editor', kind: 'subscription' },
];

/** The base files: a reader, a barrel, a chrome registry, a menu, a key table and a dispatcher. */
export const BASE: Readonly<Record<string, string>> = {
  'packages/core/src/store/index-read.ts': `
export function readIndex(part: unknown): number[] { return [1, 2, 3]; }
export function unusedRead(): number { return 0; }
`,
  'packages/core/src/store/index.ts': `export * from './index-read.ts';\n`,
  'packages/core/src/index.ts': `export * from './store/index.ts';\nexport * from './editor/selectors.ts';\n`,
  'packages/core/src/editor/chrome-controls.ts': `
export const CHROME_GROUPS = [
  { id: 'font', labelKey: 'a', controls: [
    { id: 'bold', labelKey: 'b', paths: null, kind: 'command' },
    { id: 'italic', labelKey: 'c', paths: null, kind: 'command' },
  ] },
] as const;
`,
  'packages/core/src/editor/chrome-menus.ts': `
const item = (slot: string, shortcut?: string) => shortcut === undefined ? { kind: 'item', slot } : { kind: 'item', slot, shortcut };
export const CHROME_MENUS = [
  { id: 'format', labelKey: 'm', entries: [item('font.bold', 'Mod+B'), item('font.italic', 'Mod+I')] },
];
`,
  'packages/core/src/editor/commands.ts': `
function toggle(editor: { toggle(w: string): void }, which: string): void { editor.toggle(which); }
export function runSlot(editor: { toggle(w: string): void }, id: string): void {
  switch (id) {
    case 'font.bold':
      return toggle(editor, 'bold');
    case 'font.italic':
      return toggle(editor, 'italic');
  }
}
`,
  'packages/core/src/editor/history-keys.ts': `
export interface Keys { readonly key: string; readonly ctrlKey: boolean; readonly metaKey: boolean; readonly shiftKey: boolean }
export function historyOf(event: Keys): 'undo' | 'redo' | null {
  if (!(event.metaKey || event.ctrlKey)) return null;
  const key = event.key.toLowerCase();
  if (key === 'y') return 'redo';
  if (key === 'z') return event.shiftKey ? 'redo' : 'undo';
  return null;
}
`,
  'packages/core/src/editor/grid-keys.ts': `
import { historyOf } from './history-keys.ts';
const TOGGLES: Readonly<Record<string, string>> = { b: 'bold', i: 'italic' };
function typesText(e: KeyboardEvent): boolean { return [...e.key].length === 1; }
export function handleKey(host: { undo(): void; redo(): void; toggle(w: string): void; edit(t: string): void; clear(): void }, e: KeyboardEvent): void {
  const mod = e.ctrlKey || e.metaKey;
  const done = () => e.preventDefault();
  const history = historyOf(e);
  if (history) {
    done();
    if (history === 'undo') host.undo();
    else host.redo();
    return;
  }
  const toggle = mod && !e.altKey && !e.shiftKey ? e.key.toLowerCase() : '';
  if (Object.hasOwn(TOGGLES, toggle)) return (done(), host.toggle(TOGGLES[toggle]!));
  if (typesText(e)) return (done(), host.edit(e.key));
  if (e.key === 'Delete') return (done(), host.clear());
}
`,
  'packages/core/src/editor/selectors.ts': `
import { readIndex } from '../store/index.ts';
export function cellCount(part: unknown): number { return readIndex(part).length; }
`,
  'packages/react/src/Panel.tsx': `
import { cellCount } from '@xlsx-editor.dev/core';
export function Panel(props: { part: unknown; editor: { subscribe(f: () => void): () => void } }) {
  const off = props.editor.subscribe(() => undefined);
  return <div>{cellCount(props.part)}</div>;
}
`,
};

/** The inventory of the base files with changes applied; a `null` value deletes a file. */
export function inventoryOf(
  label: string,
  changes: Readonly<Record<string, string | null>> = {}
): Inventory {
  const files: Record<string, string> = { ...BASE };
  for (const [path, text] of Object.entries(changes)) {
    if (text === null) delete files[path];
    else files[path] = text;
  }
  return buildInventory(memoryTree(label, files), { readers: READERS });
}

/** A passing record for one subject in one adapter and state. */
export function pass(
  inv: Inventory,
  id: string,
  adapter: Adapter,
  state: SubjectState,
  check = 'case.one',
  opts: { inputDigest?: string; expected?: string; actual?: string; fingerprint?: string } = {}
): OutcomeEvidence {
  const subject = [...inv.routes, ...inv.consumers, ...inv.dynamic].find((s) => s.id === id);
  if (!subject) throw new Error(`no subject ${id}`);
  const kind: SubjectKind = id.startsWith('consumer:')
    ? 'consumer'
    : id.startsWith('dynamic:')
      ? 'dynamic'
      : 'route';
  return {
    subject: { kind, id },
    fingerprint: opts.fingerprint ?? subject.fingerprint,
    check,
    adapter,
    state,
    inputDigest: opts.inputDigest ?? sha256('input').slice(0, 32),
    expected: opts.expected ?? 'applied',
    actual: opts.actual ?? 'applied',
  };
}

/** Passing records for every required adapter and state of a subject. */
export function full(inv: Inventory, id: string, check = 'case.one'): OutcomeEvidence[] {
  const subject = [...inv.routes, ...inv.consumers].find((s) => s.id === id);
  if (!subject) throw new Error(`no subject ${id}`);
  return subject.adapters.flatMap((a) => subject.states.map((s) => pass(inv, id, a, s, check)));
}
