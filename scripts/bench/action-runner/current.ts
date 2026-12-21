// Bind runtime checks to the source they exercised. A keyboard action and a
// direct editor call may reach the same operation. They have separate evidence.
import { createHash } from 'node:crypto';
import type { ActionReport } from '../action/schema.ts';
import {
  parseEvidence,
  subjectsOf,
  type Inventory,
  type OutcomeEvidence,
} from '../action-inventory/index.ts';
import {
  storeChecks,
  verifyStoreChecks,
  type StoreCheck,
} from '../action-store-evidence/store-checks.ts';

const digest = (value: string) => createHash('sha256').update(value).digest('hex');
// Keep literal results, including generated cell text, inside the check.
const resultCode = (value: string) => 'v-' + digest(value).slice(0, 40);
const DIRECT_CALL = new Map([
  ['editor.load', 'load'],
  ['editor.select', 'select'],
  ['editor.redo', 'redo'],
  ['editor.undo', 'undo'],
  ['editor.enter-value', 'enterValue'],
  ['editor.snapshot', 'snapshot'],
]);

export function currentEvidence(
  head: Inventory,
  report: ActionReport,
  store: readonly StoreCheck[] = storeChecks()
) {
  const subjects = subjectsOf(head);
  const records: OutcomeEvidence[] = [];
  const errors = verifyStoreChecks(store);
  function add(id: string, row: Omit<OutcomeEvidence, 'subject' | 'fingerprint' | 'adapter'>) {
    const subject = subjects.get(id);
    if (!subject) {
      errors.push('Unresolved check ' + row.check);
      return;
    }
    records.push({
      subject: { kind: subject.kind, id },
      fingerprint: subject.fingerprint,
      adapter: 'core',
      ...row,
    });
  }
  for (const row of store) {
    add(row.id, {
      check: row.check,
      state: 'active',
      inputDigest: row.inputDigest,
      expected: resultCode(row.expected),
      actual: resultCode(row.actual),
    });
  }
  for (const row of report.cases) {
    const method = row.route && DIRECT_CALL.get(row.route);
    if (!method) continue;
    const { fixture, seed } = report.run;
    add('editor-api:XlsxEditorInstance#' + method, {
      check: row.checks[0]!,
      state: row.state === 'read-only' ? 'read-only' : 'editable',
      inputDigest: digest(JSON.stringify([fixture.digest, seed, row.case, row.route, row.state])),
      expected: row.expected,
      actual: row.complete && row.actual !== null ? row.actual : 'unverified',
    });
  }
  const parsed = parseEvidence({ schema: 1, records });
  if (!parsed.ok) return { records: [], errors: errors.concat(parsed.errors) };
  return { records: parsed.records, errors };
}
