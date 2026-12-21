/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The coverage report of the function register (server-workbook-calculation task 4.1;
// `functions.md`, "Report coverage by family and signature. Count partial, unavailable and
// prohibited entries outside verified coverage. For full coverage require all applicable signatures
// and modes. Publish remaining exceptions explicitly."). Pure: counts and fixed words only.
import { INVESTIGATIONS, STORED_HELPERS } from './investigations';
import type { Register } from './register';
import { STATUSES, type ModeCoverage, type OwnerTask, type Status } from './types';

export type StatusCounts = Record<Status, number>;

export interface CoverageException {
  readonly name: string;
  readonly status: Status;
  readonly owner: OwnerTask;
  readonly next: string;
}

export interface CoverageReport {
  readonly version: number;
  readonly digest: string;
  readonly entries: number;
  readonly standard: number;
  readonly extension: number;
  readonly byStatus: StatusCounts;
  /** Verified entries of all entries: the only coverage that the register claims. */
  readonly verified: { readonly count: number; readonly of: number };
  readonly byFamily: Readonly<Record<string, StatusCounts>>;
  readonly byTreatment: Readonly<Record<string, StatusCounts>>;
  readonly byOwner: Readonly<Record<string, StatusCounts>>;
  readonly modes: readonly (ModeCoverage & { readonly name: string })[];
  readonly signatures: {
    readonly reviewed: number;
    readonly modes: number;
    readonly completeModes: number;
  };
  readonly evidence: {
    readonly records: number;
    readonly passing: number;
    /** Passing records that no reviewed signature holds: they count toward `partial` only. */
    readonly unbound: number;
    readonly gaps: number;
  };
  /** Kept outside every total above. */
  readonly separate: {
    readonly investigations: number;
    readonly helpers: number;
    readonly prohibited: number;
  };
  /** Every entry that is not verified, and every prohibited entry without proof of inertness. */
  readonly exceptions: readonly CoverageException[];
  /** True only when no exception remains. */
  readonly complete: boolean;
}

const zero = (): StatusCounts => Object.fromEntries(STATUSES.map((s) => [s, 0])) as StatusCounts;

/** The coverage report of `register`. */
export function coverageReport(register: Register): CoverageReport {
  const byStatus = zero();
  const byFamily: Record<string, StatusCounts> = {};
  const byTreatment: Record<string, StatusCounts> = {};
  const byOwner: Record<string, StatusCounts> = {};
  const exceptions: CoverageException[] = [];
  let modes = 0;
  let completeModes = 0;
  let reviewed = 0;
  let passing = 0;
  let unbound = 0;
  let gaps = 0;
  for (const e of register.list) {
    byStatus[e.status]++;
    (byFamily[e.family] ??= zero())[e.status]++;
    (byTreatment[e.treatment] ??= zero())[e.status]++;
    (byOwner[e.owner] ??= zero())[e.status]++;
    reviewed += e.signatures.filter((s) => s.review).length;
    modes += e.modes.length;
    completeModes += e.modes.filter(
      (m) => m.reviewed && m.missing.length === 0 && m.gaps === 0
    ).length;
    passing += e.passes;
    unbound += e.unbound.length;
    gaps += e.gaps.length;
    if (e.status !== 'verified' && e.next !== null)
      exceptions.push({ name: e.name, status: e.status, owner: e.owner, next: e.next });
    else if (e.status !== 'verified' && e.status !== 'prohibited')
      exceptions.push({ name: e.name, status: e.status, owner: e.owner, next: 'unresolved' });
  }
  const standard = register.list.filter((e) => e.definition !== 'extension').length;
  return {
    version: register.version,
    digest: register.digest,
    entries: register.list.length,
    standard,
    extension: register.list.length - standard,
    byStatus,
    verified: { count: byStatus.verified, of: register.list.length },
    byFamily,
    byTreatment,
    byOwner,
    modes: register.list.flatMap((e) => e.modes.map((m) => ({ name: e.name, ...m }))),
    signatures: { reviewed, modes, completeModes },
    evidence: { records: passing + gaps, passing, unbound, gaps },
    separate: {
      investigations: INVESTIGATIONS.length,
      helpers: STORED_HELPERS.length,
      prohibited: INVESTIGATIONS.filter((i) => i.prohibited).length,
    },
    exceptions,
    complete: exceptions.length === 0,
  };
}

/** The report as short lines for a terminal. */
export function coverageText(r: CoverageReport): string {
  const counts = (c: StatusCounts) => STATUSES.map((s) => `${s} ${c[s]}`).join(', ');
  const lines = [
    `function register version ${r.version} (${r.digest.slice(0, 12)})`,
    `entries ${r.entries}: ${r.standard} standard, ${r.extension} extension`,
    `status: ${counts(r.byStatus)}`,
    `verified coverage: ${r.verified.count} of ${r.verified.of}`,
    `signatures: ${r.signatures.reviewed} reviewed, ${r.signatures.completeModes} of ${r.signatures.modes} modes complete`,
    `evidence: ${r.evidence.passing} passing (${r.evidence.unbound} without a reviewed signature), ${r.evidence.gaps} gaps`,
    `separate: ${r.separate.investigations} investigations, ${r.separate.helpers} stored helpers, ${r.separate.prohibited} prohibited`,
    'by treatment:',
    ...Object.entries(r.byTreatment).map(([k, c]) => `  ${k}: ${counts(c)}`),
    'by owner task:',
    ...Object.entries(r.byOwner)
      .sort(([a], [b]) => a.localeCompare(b))
      .map(([k, c]) => `  ${k}: ${counts(c)}`),
    `exceptions: ${r.exceptions.length}; complete: ${r.complete ? 'yes' : 'no'}`,
  ];
  return lines.join('\n');
}
