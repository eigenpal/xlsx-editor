// Both subscription sites run for every editor.on('change') below. A host saves edits
// but ignores load and close events. The saved workbook must reopen with the edit in
// A1 (ECMA-376 Part 1, 18.3.1.4, x:c, CT_Cell, and 18.3.1.96, x:v, ST_Xstring).
// Event order follows DocumentChange and the contract of XlsxEditorInstance.destroy.

import { createXlsxEditor } from '../../../../packages/core/src/editor/create-editor.ts';
import type { DocumentChange } from '../../../../packages/core/src/editor/editor-events.ts';
import type { XlsxEditorInstance } from '../../../../packages/core/src/editor/editor-instance.ts';
import { openPickedWorkbook } from '../../../../packages/core/src/editor/file-open.ts';
import type { FontSource } from '../../../../packages/core/src/layout/index.ts';
import type { FileCheck } from './core-cases.ts';
import { plainBook } from './fixtures.ts';
import type { Faults, Observed } from './save-cases.ts';
import { EVENT_SUBSCRIBE, LISTENERS_ON } from './subjects.ts';

export const EVENT_SCENARIO = 'editor-change';
const writes = ['7', '8', '9', '10'] as const;

export function eventInputs(): Uint8Array[] {
  return [
    plainBook(1),
    new Uint8Array(0),
    plainBook(2),
    new TextEncoder().encode(JSON.stringify(writes)),
  ];
}

// Each notice records the source, the revision of the event and the live revision.
// The listener that commits first can advance the latter before the save listener runs.
export function eventChecks(): FileCheck[] {
  const want = {
    active: {
      opened: true,
      draft: true,
      refused: 1,
      failures: 0,
      notes: [['edit', 1, 1]],
      saved: true,
    },
    inactive: { edited: true, revision: 2, notes: 0, saves: 0 },
    reopened: {
      opened: true,
      edited: true,
      once: ['load'],
      previous: 0,
      notes: [
        ['load', 0, 1],
        ['edit', 1, 1],
      ],
      saved: true,
    },
    disposed: {
      draft: true,
      notes: [['edit', 2, 2]],
      saved: true,
      empty: true,
      same: true,
      later: 0,
    },
  };
  return (['active', 'inactive', 'reopened', 'disposed'] as const).map((state) => ({
    check: `files.event.${state}`,
    scenario: EVENT_SCENARIO,
    subjects: [
      [LISTENERS_ON, state],
      [EVENT_SUBSCRIBE, state],
    ],
    expected: want[state],
  }));
}

/** Reopen a single save in a different editor. No snapshot from the writer can supply the answer. */
export async function savedA1(fonts: FontSource[], saves: (Uint8Array | null)[], expected: string) {
  if (saves.length !== 1 || !saves[0]) return false;
  const reader = createXlsxEditor({ fonts });
  try {
    const s = await reader.load(saves[0]);
    return s.status === 'ready' && s.activeCell?.ref === 'A1' && s.activeCell.content === expected;
  } finally {
    reader.destroy();
  }
}

function listen(editor: XlsxEditorInstance) {
  const notes: [string, number, number][] = [];
  const saves: (Uint8Array | null)[] = [];
  const off = editor.on('change', (c: DocumentChange) => {
    notes.push([c.source ?? 'edit', c.revision, editor.snapshot().revision]);
    if (!c.source) saves.push(editor.save());
  });
  return { notes, saves, off };
}

export async function eventScenario(
  editor: XlsxEditorInstance,
  fonts: FontSource[],
  f: Faults
): Promise<Observed> {
  const [first, broken, next] = eventInputs();
  const out: Observed = {};
  const opened = (await editor.load(first)).status === 'ready';
  const draft = editor.setEditText(writes[0]).ok;
  let refused = 0;
  let failures = 0;
  editor.on('openFailure', () => failures++);
  editor.on('rejection', (r) => {
    if (r.code !== 'open-failed') return;
    refused++;
    if (!f.skipListenerCommit) editor.commitEdit();
  });
  // A failed pick restores the open draft. An earlier listener commits it immediately.
  const old = listen(editor);
  await openPickedWorkbook(editor, broken);
  out['files.event.active'] = {
    opened,
    draft,
    refused,
    failures,
    notes: old.notes.splice(0),
    saved: await savedA1(fonts, old.saves.splice(0), writes[0]),
  };
  if (!f.leakEditorListener) old.off();
  const edited = editor.enterValue(writes[1]).ok;
  out['files.event.inactive'] = {
    edited,
    revision: editor.snapshot().revision,
    notes: old.notes.length,
    saves: old.saves.length,
  };

  let committed = false;
  editor.on('change', (c) => {
    if (c.source === 'load' && !f.skipListenerCommit) committed = editor.enterValue(writes[2]).ok;
  });
  const once: string[] = [];
  const stop = editor.on('change', (c) => {
    once.push(c.source ?? 'edit');
    if (!f.leakEditorListener) stop();
  });
  const current = listen(editor);
  const reopened = await editor.load(next);
  out['files.event.reopened'] = {
    opened: reopened.status === 'ready',
    edited: committed,
    once: [...once],
    previous: old.notes.length,
    notes: current.notes.splice(0),
    saved: await savedA1(fonts, current.saves.splice(0), writes[2]),
  };

  // The last edit must reach the save listener before release. A later load and close
  // must not reach it. A close would report a change if the listener stayed attached.
  const finalDraft = editor.setEditText(writes[3]).ok;
  if (!f.skipListenerDestroy) editor.destroy();
  const kept = editor.snapshot();
  const notes = current.notes.splice(0);
  const saved = await savedA1(fonts, current.saves.splice(0), writes[3]);
  const after = await editor.load(first);
  editor.close();
  out['files.event.disposed'] = {
    draft: finalDraft,
    notes,
    saved,
    empty: kept.status === 'empty' && kept.sheets.length === 0,
    same: after === kept,
    later: current.notes.length,
  };
  return out;
}
