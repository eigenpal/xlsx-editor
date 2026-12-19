import { checkReport } from '../action/reconcile.ts';
import { counterId } from '../action/reads.ts';
import type { ActionReport, DecisionRecord } from '../action/schema.ts';
import { review, type WorkReview } from '../action-report/review.ts';
import { counters, limits, type Case } from './catalog.ts';
import { readBaseline, revision } from './files.ts';
import type { Options } from './options.ts';
import { identityGaps } from './observe.ts';
import { collect } from './record.ts';

export interface WorkResult {
  report: ActionReport;
  review: WorkReview;
  diagnostics: string[];
  failed: boolean;
}

function describe(row: Case | undefined, d: DecisionRecord): string {
  const metric = row && counters(row).find((m) => counterId(m.key) === d.counter);
  return [
    d.case,
    d.phase,
    metric?.source ?? d.owner,
    d.counter,
    d.reason ?? d.outcome,
    'expected',
    d.bound,
    d.limit,
    'got',
    d.actual ?? 'unknown',
    d.unit,
    'caller',
    d.callers[0] ?? 'unknown',
    '\n  bun run bench:actions',
    ...d.reproduce,
  ].join(' ');
}

/**
 * The cases of `rows` whose base record does not match the trusted case definition. The base is
 * untrusted: its check IDs, route, callers, counter identities and terminal action states must
 * pass the same identity check as the head. Each case is checked alone, with its root actions and
 * every descendant, so a base that ran fewer cases or other cases stays comparable for the rest.
 * A case that the base does not list is new: it has no baseline and needs no check.
 */
export function changedBaseCases(base: ActionReport, rows: readonly Case[]): string[] {
  const parents = new Map(base.actions.map((action) => [action.id, action.parent]));
  const rootOf = (id: number): number | null => {
    let current = id;
    // A parent chain never exceeds the number of actions; a longer walk is a cycle.
    for (let steps = 0; steps <= base.actions.length; steps++) {
      const parent = parents.get(current);
      if (parent === undefined || parent === null) return current;
      current = parent;
    }
    return null;
  };
  const changed: string[] = [];
  for (const row of rows) {
    const listed = base.cases.filter((item) => item.case === row.id);
    if (listed.length === 0) continue;
    const roots = new Set(
      base.actions.filter((a) => a.kind === row.id && a.parent === null).map((a) => a.id)
    );
    const actions = base.actions.filter((a) => a.kind === row.id || roots.has(rootOf(a.id) ?? -1));
    const ids = new Set(actions.map((a) => a.id));
    const part: ActionReport = {
      ...base,
      cases: listed,
      actions,
      lifecycle: base.lifecycle.filter((event) => ids.has(event.action)),
      work: base.work.filter((w) => ids.has(w.action)),
    };
    if (identityGaps(part, [row]).length > 0) changed.push(row.id);
  }
  return changed;
}

export function assess(
  report: ActionReport,
  rows: readonly Case[],
  base?: ActionReport | null
): WorkResult {
  const diagnostics: string[] = [];
  if (!checkReport(report).ok) throw new Error('Invalid run.');
  const gaps = identityGaps(report, rows);
  diagnostics.push(...gaps);
  const changedCases = base ? changedBaseCases(base, rows) : [];
  for (const id of changedCases) diagnostics.push(id + ' comparison base does not match the case.');
  const result = review(report, limits(rows), base === undefined ? {} : { base, changedCases });
  const assessed = { ...report, decisions: result.decisions };
  if (!checkReport(assessed).ok) throw new Error('Invalid decision.');
  if (!report.complete) diagnostics.push('Incomplete run. ' + report.gaps.join(', '));
  for (const finding of result.cases) diagnostics.push(finding.case + ' ' + finding.reason);
  const noted = new Set<string>();
  for (const d of assessed.decisions) {
    if (d.outcome === 'pass' || noted.has(d.case)) continue;
    diagnostics.push(
      describe(
        rows.find((r) => r.id === d.case),
        d
      )
    );
    noted.add(d.case);
  }
  if (result.comparison) {
    const { entries, differences } = result.comparison;
    const reasons = new Set(entries.filter((e) => e.status === 'unavailable').map((e) => e.reason));
    for (const reason of reasons) diagnostics.push('Comparison unavailable. ' + reason);
    for (const difference of differences)
      diagnostics.push(
        [
          difference.case,
          'first change in totals across samples',
          difference.owner,
          difference.phase,
          difference.counter,
          difference.before ?? 'unknown',
          'to',
          difference.after ?? 'unknown',
          difference.unit,
        ].join(' ')
      );
    for (const [index, warning] of entries.entries()) {
      if (!['new-warning', 'worsened', 'missing-case'].includes(warning.status)) continue;
      const decision = assessed.decisions[index];
      diagnostics.push(
        [
          warning.status,
          warning.case,
          warning.phase,
          warning.owner,
          warning.counter,
          warning.before ?? 'unknown',
          'to',
          warning.after ?? 'unknown',
          'delta',
          warning.delta ?? 'unknown',
          warning.unit,
          'limit',
          warning.limit,
          'callers',
          ...warning.callers,
          ...(decision ? ['\n  bun run bench:actions', ...decision.reproduce] : []),
        ].join(' ')
      );
    }
  }
  return {
    report: assessed,
    review: result,
    failed: result.failed || !report.complete || gaps.length > 0,
    diagnostics,
  };
}

export async function checkWork(root: string, options: Options): Promise<WorkResult> {
  let base: ActionReport | null | undefined;
  let invalid = false;
  if (options.compare !== undefined) {
    try {
      base = readBaseline(root, options.compare);
    } catch {
      invalid = true;
      base = null;
    }
  }
  const report = await collect({
    ...options,
    revision: revision(root),
    instrumentation: options.mode === '--trace' ? 'events' : 'counters',
  });
  const result = assess(report, options.cases, base);
  if (invalid) {
    result.diagnostics.push('Invalid comparison file. The absolute checks still ran.');
    result.failed = true;
  }
  return result;
}

export function describeWork({ report, review }: WorkResult): string {
  const { run } = report;
  const lines = [
    [run.revision, run.fixture.id, run.profile, run.samples, 'samples', run.warmup, 'warmup'].join(
      ' '
    ),
    report.cases.map((item) => item.case).join(', '),
  ];
  for (const item of report.cases) {
    const counts = report.decisions.filter(
      (d) => d.case === item.case && d.actual !== null && d.actual > 0
    );
    // Compare like units only. A cell visit is not a call, a byte or a row.
    const peaks = new Map<string, DecisionRecord>();
    for (const d of counts) if ((peaks.get(d.unit)?.actual ?? 0) < d.actual!) peaks.set(d.unit, d);
    lines.push(
      item.case +
        ' ' +
        (item.actual ?? 'unknown') +
        ' ' +
        [...peaks.values()]
          .map((d) => d.owner + '.' + d.counter + '=' + d.actual + ' ' + d.unit)
          .join(', ')
    );
  }
  const { pass, fail, warn, unavailable } = review.summary;
  lines.push([pass, 'pass', fail, 'fail', warn, 'warn', unavailable, 'unavailable'].join(' '));
  return lines.join('\n');
}
