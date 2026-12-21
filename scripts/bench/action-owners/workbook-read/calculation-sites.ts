// The session path owns the three cancellation listeners of a calculation.
// A new site on either side of the session must still fail the inventory check.
import { subjectsOf, type Inventory } from '../../action-inventory/index.ts';
import {
  FIXED_SUBJECTS as ORIGINAL,
  subjectProblems as originalProblems,
} from './revision-checks.ts';
import type { FixedSubject } from './subjects.ts';

const SRC = 'consumer:packages/server/src/';
const PATH =
  SRC + 'workbook-access/calculations.ts#createCalculationPath:adapter.addEventListener:';
export const JOIN =
  SRC +
  'supervisor/calculation-coordinator.ts#CalculationCoordinator.#join:adapter.addEventListener:1';
export const SESSION = PATH + '1';
export const HOST = PATH + '2';
const sites: readonly FixedSubject[] = [SESSION, HOST, JOIN].map((id) => ({
  id,
  kind: 'consumer',
  adapters: ['server'],
  states: ['active', 'inactive', 'reopened', 'disposed'],
}));

export const FIXED_SUBJECTS = [...ORIGINAL, ...sites];

export function withoutCalculationJoin(head: Inventory): Inventory {
  return { ...head, consumers: head.consumers.filter((c) => c.id !== JOIN) };
}

export function subjectProblems(head: Inventory) {
  const subjects = subjectsOf(head);
  const own = new Set(sites.map((s) => s.id));
  const problems = originalProblems({
    ...head,
    consumers: head.consumers.filter((s) => !own.has(s.id)),
  });
  sites.forEach((s, i) => {
    const actual = subjects.get(s.id);
    const index = ORIGINAL.length + i;
    if (!actual) return problems.push({ code: 'missing', index });
    if (actual.kind !== s.kind) problems.push({ code: 'kind', index });
    if (actual.adapters.length !== 1 || actual.adapters[0] !== 'server')
      problems.push({ code: 'adapters', index });
    if (
      actual.states.length !== s.states.length ||
      s.states.some((state) => !actual.states.includes(state))
    )
      problems.push({ code: 'states', index });
  });
  return problems;
}
