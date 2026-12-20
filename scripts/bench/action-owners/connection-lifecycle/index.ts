// The connected session owner runs bounded lifecycle checks on synthetic workbooks.
// The current inventory supplies the fingerprints. A missing case, missed control, drift or
// execution failure is a check error. An observed mismatch keeps the failing outcome intact.
import {
  parseEvidence,
  subjectsOf,
  type Inventory,
  type OutcomeEvidence,
} from '../../action-inventory/index.ts';
import { ROOT, harnessDigest } from '../supervisor/harness.ts';
import { inputDigest } from '../supervisor/observe.ts';
import { diskInventory } from '../table-ops/disk-inventory.ts';
import { SITES, type Trials, type Site } from './common.ts';

const dir = 'scripts/bench/action-owners/';
const own = dir + 'connection-lifecycle/';
const kit = [
  ...['common', 'index', 'binding', 'server', 'adapter', 'adapter-unit', 'watch', 'mount'].map(
    (f) => own + f + '.ts'
  ),
  ...[
    'files/core-cases',
    'files/spies',
    'files/fixtures',
    'supervisor/observe',
    'supervisor/harness',
    'table-ops/disk-inventory',
  ].map((f) => dir + f + '.ts'),
  'scripts/fixtures/builder.ts',
];
const sources = [
  ...[
    'connected-editor',
    'xlsx-editor',
    'connection/controller',
    'connection/inputs',
    'connection/watches/client',
  ].map((f) => 'packages/core/src/editor/' + f + '.ts'),
  ...['binding/binding', 'bridge', 'bridge-view', 'watches/hub'].map(
    (f) => 'packages/server/src/workbook-connection/' + f + '.ts'
  ),
  'packages/react/src/XlsxEditorRoot.tsx',
  'packages/vue/src/XlsxEditorRoot.ts',
];
const identity = () => ({ code: harnessDigest(sources), kit: harnessDigest(kit) });
const loaded = identity();
const labels = Object.keys(SITES) as Site[];
const same = (a: readonly string[], b: readonly string[]) =>
  a.length === b.length && a.every((v, i) => v === b[i]);

/** Require the same kind, adapter list, state list, owner and fingerprint as the executed source. */
export function drift(head: Inventory, disk: Inventory) {
  const issues: string[] = [];
  if (!head.complete || !disk.complete || head.skipped.length || disk.skipped.length)
    issues.push('incomplete');
  if (head.schema !== disk.schema || head.treeDigest !== disk.treeDigest) issues.push('source');
  const requested = subjectsOf(head);
  const executed = subjectsOf(disk);
  for (const name of labels) {
    const fixed = SITES[name];
    const a = requested.get(fixed.id);
    const b = executed.get(fixed.id);
    if (
      !a ||
      !b ||
      a.kind !== fixed.kind ||
      b.kind !== fixed.kind ||
      a.owner !== b.owner ||
      a.fingerprint !== b.fingerprint ||
      !same(a.adapters, fixed.adapters) ||
      !same(a.states, fixed.states) ||
      !same(b.adapters, fixed.adapters) ||
      !same(b.states, fixed.states)
    )
      issues.push('drift.' + name);
  }
  return issues;
}

export interface Checked {
  readonly records: OutcomeEvidence[];
  readonly errors: string[];
}

// Missing fault runs and omitted race variants are errors even with full state coverage.
const requiredControls: Record<Site, readonly string[]> = {
  editor: ['retain-store', 'retain-old-store'],
  controller: ['retain-timer', 'lost-release'],
  inputs: ['lost-settlement'],
  client: ['retain-watch', 'revived-watch'],
  hub: ['late-delivery', 'retain-timer', 'wrong-page'],
  bridge: ['late-delivery', 'retain-timer', 'wrong-page', 'ignore-close'],
  binding: ['retain-timer', 'run-after-disposal'],
  listener: ['miss-abort', 'retain-after-timeout', 'retain-on-reopen', 'omit-abort'],
};
const variants: Partial<Record<Site, readonly string[]>> = {
  controller: [
    'receipt-late.disposed',
    'receipt-baseline.disposed',
    'busy-late.disposed',
    'busy-baseline.disposed',
  ],
  client: ['subscribe.disposed'],
  hub: ['retry-late.disposed', 'retry-baseline.disposed'],
  bridge: [
    'retry-late.disposed',
    'retry-baseline.disposed',
    'inflight.disposed',
    'queued.disposed',
  ],
  listener: ['recycled.reopened', 'revision.reopened'],
};

/** Bind only executed observations. Check every control against its own measurement. */
export function collect(
  head: Inventory,
  runs: readonly Trials[],
  includeAdapters: boolean
): Checked {
  const subjects = subjectsOf(head);
  const records: OutcomeEvidence[] = [];
  const errors: string[] = [];
  const seen = new Set<string>();
  const faults = new Set<string>();
  for (const { observations, controls } of runs) {
    for (const c of controls) {
      const key = [c.site, c.adapter, c.fault].join('.');
      if (faults.has(key) || !c.detected || !requiredControls[c.site].includes(c.fault))
        errors.push('control.' + key);
      if (c.detected) faults.add(key);
    }
    for (const o of observations) {
      const s = SITES[o.site];
      const subject = subjects.get(s.id);
      if (
        !subject ||
        subject.kind !== s.kind ||
        !s.adapters.some((a) => a === o.adapter) ||
        !s.states.some((state) => state === o.state) ||
        !o.check.startsWith(['connection-lifecycle', o.adapter, o.site, ''].join('.')) ||
        !o.check.endsWith('.' + o.state) ||
        seen.has(o.check)
      ) {
        errors.push('case.' + o.site);
        continue;
      }
      seen.add(o.check);
      if (o.expected !== o.actual) errors.push('outcome.' + o.check);
      records.push({
        subject: { kind: s.kind, id: s.id },
        fingerprint: subject.fingerprint,
        check: o.check,
        adapter: o.adapter,
        state: o.state,
        inputDigest: inputDigest(o.check, { kit: loaded.kit, adapter: o.adapter, state: o.state }),
        expected: o.expected,
        actual: o.actual,
      });
    }
  }
  for (const name of labels) {
    const site = SITES[name];
    for (const adapter of site.adapters) {
      if (!includeAdapters && (adapter === 'react' || adapter === 'vue')) continue;
      for (const state of site.states) {
        const check = ['connection-lifecycle', adapter, name, 'release', state].join('.');
        if (!seen.has(check)) errors.push('missing.' + check);
      }
      for (const variant of variants[name] ?? []) {
        const check = ['connection-lifecycle', adapter, name, variant].join('.');
        if (!seen.has(check)) errors.push('missing.' + check);
      }
      for (const fault of requiredControls[name]) {
        const key = [name, adapter, fault].join('.');
        if (!faults.has(key)) errors.push('missing-control.' + key);
      }
    }
  }
  const parsed = parseEvidence({ schema: 1, records });
  return parsed.ok
    ? { records: parsed.records, errors }
    : { records: [], errors: [...errors, ...parsed.errors] };
}

export async function runChecks(head: Inventory, includeAdapters = true): Promise<Checked> {
  try {
    const before = identity();
    if (before.code !== loaded.code || before.kit !== loaded.kit)
      return { records: [], errors: ['changed-before'] };
    const errors = drift(head, diskInventory(ROOT));
    if (errors.length) return { records: [], errors };
    const { bindingTrials } = await import('./binding.ts');
    const { serverTrials } = await import('./server.ts');
    const results = [await bindingTrials(), await serverTrials()];
    if (includeAdapters) {
      const { adapterUnit } = await import('./adapter-unit.ts');
      results.push(adapterUnit());
    }
    const after = identity();
    if (after.code !== before.code || after.kit !== before.kit)
      return { records: [], errors: ['changed-during'] };
    return collect(head, results, includeAdapters);
  } catch {
    return { records: [], errors: ['connection-lifecycle.execution'] };
  }
}
