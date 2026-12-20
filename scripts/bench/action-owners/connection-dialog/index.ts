import { spawnSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { join } from 'node:path';
import { isDeepStrictEqual } from 'node:util';
import {
  EVIDENCE_SCHEMA,
  parseEvidence,
  type Inventory,
  type OutcomeEvidence,
} from '../../action-inventory/index.ts';
import { outcomeCode } from '../cell-text/index.ts';
import type { Host } from '../cell-text/subjects.ts';
import { book } from './book.ts';

const readers = [
  ['sheet', 'sheetIndex', 1],
  ['array', 'arrayRangesOf', 1],
  ['list', 'styleLists', 1],
  ['preview', 'styleLists', 2],
] as const;
const digest = (bytes: string | Uint8Array) => createHash('sha256').update(bytes).digest('hex');
const root = join(import.meta.dir, '../../../..');
const states = ['active', 'inactive'] as const;

export function runProbe(host: Host): unknown {
  const c = spawnSync(process.execPath, [join(import.meta.dir, 'probe.ts'), host], {
    cwd: root,
    encoding: 'utf8',
    timeout: 60_000,
    maxBuffer: 16384,
    killSignal: 'SIGKILL',
    stdio: ['ignore', 'pipe', 'ignore'],
  });
  if (c.error || c.status !== 0) return null;
  try {
    return JSON.parse(c.stdout);
  } catch {
    return null;
  }
}

function expected(array: boolean, decimal: 3 | 4) {
  const format = decimal === 3 ? '0.000' : '0.0000';
  // With an unconfirmed edit, the preview must use the labeled sample
  // for an array follower. A neighboring literal still shows its own value.
  const before = array ? '-1234.5678, not recalculated' : '41';
  const after = array
    ? decimal === 3
      ? '-1234.568, not recalculated'
      : before
    : decimal === 3
      ? '41.000'
      : '41.0000';
  return {
    opened: {
      before: { open: true, preview: before, sample: array },
      after: { open: true, preview: after, sample: array },
      code: format,
      hits: { sheet: 4, array: 2, styles: 2, list: 1 },
    },
    closed: { open: false, preview: null, sample: false, idle: { preview: 0, list: 0 } },
    repeated: { sheet: 6, array: 3, styles: 3, list: 2 },
    extra: { preview: 1, list: 1 },
  };
}

export function inspect(head: Inventory, host: Host, data: unknown) {
  const records: OutcomeEvidence[] = [];
  const errors: string[] = [];
  const path = 'packages/' + host + '/src/toolbar/NumberFormatDialog.tsx#NumberFormatDialog';
  const group = 'connection-dialog.' + host;
  if (!Array.isArray(data) || data.length !== 4) return { records, errors: [group + '.missing'] };
  let index = 0;
  for (const array of [true, false])
    for (const decimal of [3, 4] as const) {
      const row: unknown = data[index++];
      const want = expected(array, decimal);
      const label = group + '.' + (array ? 'follower' : 'literal') + '.' + decimal;
      if (!isDeepStrictEqual(row, want)) {
        errors.push(label + '.outcome');
        continue;
      }
      const seen = row as typeof want;
      const input = [digest(book(array, decimal)), digest(book(!array, decimal === 3 ? 4 : 3))];
      for (const [name, reader, ordinal] of readers) {
        const id = 'consumer:' + path + ':store.' + reader + ':' + ordinal;
        const matches = head.consumers.filter((s) => s.id === id);
        const subject = matches[0];
        if (
          matches.length !== 1 ||
          !subject ||
          subject.kind !== 'read' ||
          subject.site !== path ||
          subject.reader !== 'store.' + reader ||
          subject.owner !== 'store' ||
          !isDeepStrictEqual(subject.adapters, [host]) ||
          !isDeepStrictEqual(subject.states, states)
        ) {
          errors.push(label + '.' + name + '.drift');
          continue;
        }
        for (const state of states) {
          const check = label + '.' + name + '.' + state;
          const outcome = (entry: typeof want) =>
            outcomeCode(state === 'active' ? entry.opened : [entry.opened.after, entry.closed]);
          records.push({
            subject: { kind: 'consumer', id },
            fingerprint: subject.fingerprint,
            check,
            adapter: host,
            state,
            inputDigest: digest(JSON.stringify([input, check, 'B3=9', 'A2'])),
            expected: outcome(want),
            actual: outcome(seen),
          });
        }
      }
    }
  const parsed = parseEvidence({ schema: EVIDENCE_SCHEMA, records });
  if (!parsed.ok) return { records: [], errors: [...errors, ...parsed.errors] };
  return { records: errors.length ? [] : parsed.records, errors };
}

export function runChecks(head: Inventory, browser: boolean) {
  const records: OutcomeEvidence[] = [],
    errors: string[] = [];
  if (browser)
    for (const host of ['react', 'vue'] as const) {
      const result = inspect(head, host, runProbe(host));
      records.push(...result.records);
      errors.push(...result.errors);
    }
  return { records, errors };
}
