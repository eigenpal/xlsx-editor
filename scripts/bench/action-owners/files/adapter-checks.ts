// The adapter checks of the file session step: the fixed expected observations of the React and
// Vue runs of `adapter-probe.ts`, and the bounded child process that runs them. The child output
// is untrusted data: only its fixed check keys are read, and any other shape is an error with a
// constant code. The child runs with no shell, a time limit, and an output limit.

import { spawnSync } from 'node:child_process';
import { join } from 'node:path';
import type { FileCheck } from './core-cases.ts';
import * as S from './subjects.ts';

/** The harness faults of an adapter run. */
export interface AdapterFaults {
  readonly leakEditorListener?: boolean;
  readonly skipUnmount?: boolean;
  readonly saveBeforeEdit?: boolean;
}
export const ADAPTER_FAULTS: AdapterFaults = {
  leakEditorListener: true,
  skipUnmount: true,
  saveBeforeEdit: true,
};

export const LAST_EDIT = '7';

/** The locale of the root: the new sheet name that the editor's translator must give. */
export const LOCALE = { sheetTabs: { newSheetName: 'Tab{n}' } };

/** The adapters that the browser part covers. */
export const ADAPTERS = ['react', 'vue'] as const;
export type FileAdapter = (typeof ADAPTERS)[number];

const PROBE = join(import.meta.dir, 'adapter-probe.ts');
const ROOT = join(import.meta.dir, '../../../..');
const TIMEOUT_MS = 180_000;
const MAX_OUTPUT = 256 * 1024;

const sessionClose = (adapter: FileAdapter): FileCheck[] => [
  {
    check: `files.${adapter}.session-close.active`,
    scenario: `adapter-${adapter}`,
    subjects: [[S.SESSION_CLOSE, 'active']],
    // Before the close, the session holds one `change` listener, and the store has two: the
    // editor's and the save source's. After it, only the editor's.
    expected: {
      opened: true,
      before: { live: 1, store: 2 },
      live: 0,
      store: 1,
      notes: 1,
      save: null,
      code: 'session-closed',
    },
  },
  {
    check: `files.${adapter}.session-close.disposed`,
    scenario: `adapter-${adapter}`,
    subjects: [[S.SESSION_CLOSE, 'disposed']],
    expected: { notes: 0, code: 'session-closed', live: 0, store: 1 },
  },
];

// The active case calls destroy directly. The disposed case unmounts the root.
// Both paths must save the final edit once and leave the same empty snapshot after a load.
const lastEdit = (adapter: FileAdapter): FileCheck[] =>
  (['active', 'disposed'] as const).map((state) => ({
    check: `files.${adapter}.last-edit.${state}`,
    scenario: `last-edit-${adapter}`,
    subjects:
      state === 'disposed' && adapter === 'react'
        ? [
            [S.EDITOR_DESTROY, state],
            [S.REACT_ROOT_CLEANUP, state],
          ]
        : [[S.EDITOR_DESTROY, state]],
    expected: {
      draft: true,
      replaced: true,
      live: 1,
      status: 'empty',
      sheets: 0,
      same: true,
      notified: false,
      store: 0,
      host: state === 'active' ? 1 : 0,
      heardEdit: true,
      savedEdit: true,
    },
  }));

/** The fixed adapter checks of `adapter`, with their expected outcomes. */
export function adapterChecks(adapter: FileAdapter): FileCheck[] {
  if (adapter === 'vue') return [...sessionClose('vue'), ...lastEdit('vue')];
  return [
    {
      check: 'files.react.root.active',
      scenario: 'adapter-react',
      subjects: [[S.REACT_ROOT_CLEANUP, 'active']],
      // The root's translator is the editor's (`createXlsxEditor`): the root locale names it.
      expected: { status: 'ready', text: 'Tab3', edited: true, notified: true, grid: true },
    },
    ...sessionClose('react'),
    {
      check: 'files.react.root.disposed',
      scenario: 'adapter-react',
      subjects: [[S.REACT_ROOT_CLEANUP, 'disposed']],
      // No open edit. A load after unmount now returns the empty snapshot.
      // A permanent loading state would violate XlsxEditorInstance.destroy.
      expected: { status: 'empty', notified: false, store: 0, host: 0 },
    },
    ...lastEdit('react'),
  ];
}

/** The checks that the harness faults of the probe must change, for each adapter. */
export const ADAPTER_CONTROLS: Readonly<Record<FileAdapter, readonly string[]>> = {
  react: [
    'files.react.session-close.active',
    'files.react.root.disposed',
    'files.react.last-edit.active',
    'files.react.last-edit.disposed',
  ],
  vue: [
    'files.vue.session-close.active',
    'files.vue.session-close.disposed',
    'files.vue.last-edit.active',
    'files.vue.last-edit.disposed',
  ],
};

export interface AdapterRun {
  readonly observed: Record<string, unknown>;
  readonly control: Record<string, unknown>;
  readonly errors: string[];
}

const isRecord = (v: unknown): v is Record<string, unknown> =>
  typeof v === 'object' && v !== null && !Array.isArray(v);

/** Read only the fixed check keys of one child result. */
export function readProbe(adapter: FileAdapter, text: string): AdapterRun {
  const empty = { observed: {}, control: {} };
  const fail = (code: string): AdapterRun => ({ ...empty, errors: [`files: ${adapter} ${code}`] });
  const line = text.trim().split('\n').pop() ?? '';
  let parsed: unknown;
  try {
    parsed = JSON.parse(line);
  } catch {
    return fail('probe output is not JSON');
  }
  if (!isRecord(parsed) || parsed.schema !== 1) return fail('probe output has another shape');
  if ('error' in parsed) return fail('probe failed');
  if (parsed.adapter !== adapter || !isRecord(parsed.observed) || !isRecord(parsed.control))
    return fail('probe output has another shape');
  const keys = new Set(adapterChecks(adapter).map((c) => c.check));
  const pick = (from: Record<string, unknown>) => {
    const out: Record<string, unknown> = {};
    for (const key of Object.keys(from)) if (keys.has(key)) out[key] = from[key];
    return out;
  };
  const extra = [parsed.observed, parsed.control].some((o) =>
    Object.keys(o as object).some((k) => !keys.has(k))
  );
  return {
    observed: pick(parsed.observed),
    control: pick(parsed.control),
    errors: extra ? [`files: ${adapter} probe output has an unknown check`] : [],
  };
}

/** Run the probe of `adapter` in a child process. */
export function runAdapter(adapter: FileAdapter): AdapterRun {
  const child = spawnSync(process.execPath, [PROBE, adapter], {
    cwd: ROOT,
    encoding: 'utf8',
    timeout: TIMEOUT_MS,
    maxBuffer: MAX_OUTPUT,
    stdio: ['ignore', 'pipe', 'ignore'],
    killSignal: 'SIGKILL',
  });
  if (child.error || child.status !== 0)
    return { observed: {}, control: {}, errors: [`files: ${adapter} probe did not finish`] };
  return readProbe(adapter, child.stdout);
}
