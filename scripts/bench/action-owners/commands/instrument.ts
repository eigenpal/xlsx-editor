// The read counters of the command checks. The page server of these checks (`browser-checks.ts`)
// serves `packages/core/src/editor/toolbar-commands.ts` with three calls wrapped, and no other
// change: the entry of `runToolbarCommand`, the read of the number format list state in
// `pickKeeps` (`editor.toolbarCommandState`), and the read of the workbook's number formats in
// `slotPatch` (`store.styleLists`). Each wrapped call asks the probe of the page
// (`page/probe.ts`), which counts it and returns the value. The source file does not change.
//
// Each anchor must occur exactly once in the current source. When one does not, the checks
// refuse to run (`anchorErrors`): a moved read never gives a count of zero.

import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import type { Plugin } from 'vite';

export const COMMANDS_SOURCE = join(
  import.meta.dir,
  '../../../../packages/core/src/editor/toolbar-commands.ts'
);

/** What a wrapped call counts. */
export type ReadKind = 'commands' | 'state' | 'styles';

/** Each anchor, and the text that replaces it. */
export const ANCHORS: readonly {
  readonly kind: ReadKind;
  readonly from: string;
  readonly to: string;
}[] = [
  {
    kind: 'commands',
    from: 'return editorCommand(editor, () => runToolbarCommandNow(editor, id, value, host));',
    to:
      "__commandRead('commands', null);\n" +
      '  return editorCommand(editor, () => runToolbarCommandNow(editor, id, value, host));',
  },
  {
    kind: 'state',
    from: "toolbarCommandState(snapshot, 'number.format').enabled &&",
    to: "__commandRead('state', toolbarCommandState(snapshot, 'number.format')).enabled &&",
  },
  {
    kind: 'styles',
    from: 'styleLists(target.pkg, target.index).numFmts',
    to: "__commandRead('styles', styleLists(target.pkg, target.index)).numFmts",
  },
];

/** The probe hook that the served module calls. Without a probe, a call returns its value. */
const HOOK = `
function __commandRead<T>(kind: 'commands' | 'state' | 'styles', value: T): T {
  const probe = (globalThis as { __commandReads?: { read<V>(k: string, v: V): V } })
    .__commandReads;
  return probe ? probe.read(kind, value) : value;
}
`;

const count = (text: string, part: string): number => text.split(part).length - 1;

/** The anchors that do not occur exactly once in `source`, as constant error codes. */
export function anchorErrors(source: string): string[] {
  return ANCHORS.filter((a) => count(source, a.from) !== 1).map(
    (a) => `commands: instrument-anchor-${a.kind}`
  );
}

/** `source` with each anchor wrapped. Throws a constant code when an anchor is not unique. */
export function instrument(source: string): string {
  const errors = anchorErrors(source);
  if (errors.length > 0) throw new Error('instrument-anchor');
  let out = source;
  for (const a of ANCHORS) out = out.replace(a.from, () => a.to);
  return out + HOOK;
}

/** The errors of the current source, read once before a page server starts. */
export function sourceErrors(): string[] {
  try {
    return anchorErrors(readFileSync(COMMANDS_SOURCE, 'utf8'));
  } catch {
    return ['commands: instrument-unreadable'];
  }
}

/** The page server plugin: it serves the command module with the read counters. */
export function commandReads(): Plugin {
  return {
    name: 'action-owners-commands-reads',
    enforce: 'pre',
    transform(code, id) {
      if (id.split('?')[0] !== COMMANDS_SOURCE) return null;
      return { code: instrument(code), map: null };
    },
  };
}
