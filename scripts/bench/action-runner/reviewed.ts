// Match every checked result against a reviewed record. A stale record in
// this tree would make the next change compare against the wrong inputs.
// This module cannot write an expectation or grant an exemption.
import {
  parseEvidence,
  parseExemptions,
  type Exemption,
  type OutcomeEvidence,
} from '../action-inventory/index.ts';
import { readJson } from './files.ts';
import { VERIFIED_PATH, MAX_PRIOR_BYTES, needsPage } from './prior.ts';

const idOf = (r: OutcomeEvidence) =>
  JSON.stringify([r.subject.id, r.subject.kind, r.adapter, r.state, r.check]);

export function recordDifferences(
  planned: readonly OutcomeEvidence[],
  observed: readonly OutcomeEvidence[]
) {
  const errors = new Set<string>();
  const byId = new Map<string, OutcomeEvidence>();
  for (const row of planned) {
    const id = idOf(row);
    if (byId.has(id)) errors.add('Duplicate record ' + row.check);
    if (row.actual !== row.expected) errors.add('Unverified record ' + row.check);
    byId.set(id, row);
  }
  for (const row of observed) {
    const id = idOf(row);
    const prior = byId.get(id);
    if (!prior) errors.add('Unreviewed check ' + row.check);
    else {
      byId.delete(id);
      if (prior.fingerprint !== row.fingerprint) errors.add('Changed source ' + row.subject.id);
      if (prior.inputDigest !== row.inputDigest) errors.add('Changed input ' + row.check);
      if (prior.expected !== row.expected || prior.expected !== row.actual)
        errors.add('Changed answer ' + row.check);
    }
  }
  for (const row of byId.values()) errors.add('Missing check ' + row.check);
  return [...errors];
}

/** A fast run checks that omitted adapter checks still exist, without claiming their outcomes. */
export function adapterRecordDifferences(
  prior: readonly OutcomeEvidence[],
  current: readonly OutcomeEvidence[]
) {
  const required = prior.filter((r) => needsPage(r.adapter) && r.actual === r.expected);
  const ids = new Set(required.map(idOf));
  return recordDifferences(
    required,
    current.filter((r) => ids.has(idOf(r)))
  );
}

export function inspectedRecords(
  root: string,
  browser: boolean,
  evidence: readonly OutcomeEvidence[],
  prior: readonly OutcomeEvidence[] = []
) {
  const errors: string[] = [];
  let exemptions: Exemption[] = [];
  try {
    const records = parseEvidence(readJson(root, VERIFIED_PATH, MAX_PRIOR_BYTES));
    const exclusions = parseExemptions(
      readJson(root, 'scripts/bench/action-runner/exemptions.json', 1024 * 1024)
    );
    if (exclusions.ok) exemptions = exclusions.records;
    else errors.push('Invalid exemption list', ...exclusions.errors);
    if (!records.ok) errors.push('Invalid reviewed records', ...records.errors);
    else {
      if (!browser) errors.push(...adapterRecordDifferences(prior, records.records));
      errors.push(
        ...recordDifferences(
          records.records.filter((row) => browser || !needsPage(row.adapter)),
          evidence
        )
      );
    }
  } catch {
    errors.push('Cannot read the reviewed records.');
  }
  return { errors, exemptions };
}
