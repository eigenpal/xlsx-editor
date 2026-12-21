import { afterAll, beforeAll, describe, expect, test } from 'bun:test';
import { mkdtempSync, rmSync, symlinkSync, truncateSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { checkReport } from '../action/reconcile.ts';
import { REPORT_LIMITS, type ActionReport } from '../action/schema.ts';
import { catalog, FIXTURE_NAMES } from './catalog.ts';
import { identityGaps } from './observe.ts';
import { ActionHarness } from '../action-cases/harness.ts';
import { readBaseline } from './files.ts';
import { options } from './options.ts';
import { collect } from './record.ts';
import { assess } from './work.ts';

const dir = mkdtempSync(join(tmpdir(), 'action-case-'));
const cases = catalog('grid.500');
const config = {
  cases,
  revision: 'worktree',
  instrumentation: 'counters' as const,
  seed: 7,
  samples: 1,
  warmup: 0,
  fixture: 'grid.500',
};
let result: ActionReport;

beforeAll(async () => {
  result = await collect(config);
  writeFileSync(join(dir, 'base.json'), JSON.stringify(result));
});
afterAll(() => rmSync(dir, { recursive: true, force: true }));

describe('selection', () => {
  test('a filter selects a case of that fixture only', () => {
    for (const args of [
      [],
      ['--unknown'],
      ['--work', '--trace'],
      ['--work', '--work'],
      ['--work', '--case', 'grid.unknown'],
      ['--work', '--fixture', 'grid.500', '--case', 'grid.refusal'],
      ['--work', '--case', ''],
      ['--work', '--fixture', '../other'],
      ['--trace'],
      ['--trace', '--case', 'grid.select', '--compare', 'a.json'],
      ['--coverage'],
      ['--consumers', '--list', '--browser'],
      ['--reads', '--base', '-c'],
      ['--reads', '--base', 'a..b'],
      ['--reads', '--staged', '--watch'],
      ['--work', '--samples', '0'],
      ['--work', '--samples', '100'],
      ['--work', '--seed', '-1'],
      ['--work', '--seed', '1e2'],
      ['--work', '--seed', '1000000000'],
      ['--reads', '--seed', '2'],
      ['--work', '--warmup', '11'],
    ])
      expect(() => options(args)).toThrow();
    expect(
      options(['--work', '--fixture', 'formulas.500', '--case', 'grid.refusal']).cases
    ).toHaveLength(1);
    expect(options(['--reads', '--staged']).base).toBe('HEAD');
  });

  test('every reproduction selects the same case and sample counts', () => {
    const review = assess(result, cases);
    expect(review.failed).toBe(false);
    expect(review.report.decisions.length).toBeGreaterThan(cases.length);
    for (const d of review.report.decisions) {
      const o = options(d.reproduce);
      expect([o.seed, o.cases.map((row) => row.id), o.fixture, o.samples, o.warmup]).toEqual([
        7,
        [d.case],
        'grid.500',
        1,
        0,
      ]);
    }
  });
});

describe('observed counts', () => {
  test('a failed reopen cannot report a successful save', async () => {
    const fixture = 'commands.grid.500';
    const selected = catalog(fixture).filter((row) => row.id === 'commands.save');
    const open = ActionHarness.prototype.open;
    let opens = 0;
    try {
      ActionHarness.prototype.open = async function (bytes) {
        if (++opens === 2) throw new Error('injected reopen failure');
        return open.call(this, bytes);
      };
      const report = await collect({ ...config, fixture, cases: selected });
      expect(opens).toBe(2);
      expect(report.cases[0]).toMatchObject({
        case: 'commands.save',
        complete: false,
        actual: null,
      });
      expect(report.actions[0]?.state).toBe('failed');
      expect(assess(report, selected).failed).toBe(true);
    } finally {
      ActionHarness.prototype.open = open;
    }
  });

  test('each fixed input has independent limits, a verified result and an attributable root', async () => {
    for (const fixture of FIXTURE_NAMES) {
      const selected = catalog(fixture);
      const report =
        fixture === 'grid.500' ? result : await collect({ ...config, cases: selected, fixture });
      const { review } = assess(report, selected);
      expect(review.failed).toBe(false);
      expect(report.actions.map((a) => a.kind)).toEqual(selected.map((row) => row.id));
      for (const row of report.cases) {
        expect(row.actual).toBe(row.expected);
        expect(row.complete).toBe(true);
        expect(
          review.decisions
            .filter((d) => d.case === row.case)
            .every((d) => d.callers.every((c) => row.callers.includes(c)))
        ).toBe(true);
      }
    }
  }, 30_000);

  test('an unrelated caller, wrong read mode and nested action cannot claim this work', () => {
    const [first, ...rest] = result.work;
    for (const item of [
      { ...first!, caller: 'unknown' },
      { ...first!, mode: 'draft' as const },
    ]) {
      expect(identityGaps({ ...result, work: [item, ...rest] }, cases).join(' ')).toContain(
        'counter identity'
      );
    }
    const actions = result.actions.map((a, i) =>
      i === 1 ? { ...a, parent: result.actions[0]!.id } : a
    );
    expect(identityGaps({ ...result, actions }, cases).join(' ')).toContain('action outcome');
    const rows = result.cases.map((c, i) => (i === 1 ? { ...c, route: 'editor.select' } : c));
    expect(identityGaps({ ...result, cases: rows }, cases)).toContain('unexpected case identity');
  });

  test('the trace must include each dispatch in order with the correct mode', async () => {
    const selected = cases.filter((row) => row.id === 'grid.commit');
    const report = await collect({ ...config, cases: selected, instrumentation: 'events' });
    expect(assess(report, selected).failed).toBe(false);
    const first = report.work.find((w) => w.counter === 'dispatches')!;
    expect(first.caller).toBe('dispatch.select');
    const work = report.work.map((w) => (w === first ? { ...w, caller: 'dispatch.flush' } : w));
    expect(identityGaps({ ...report, work }, selected).join(' ')).toContain('dispatch mismatch');
    const unlinked = {
      ...report,
      lifecycle: report.lifecycle.map((l) => ({ ...l, cause: null })),
      work: report.work.map((w) => ({ ...w, causes: [] })),
    };
    const moved = { ...report, work: report.work.map((w) => ({ ...w, generation: 42 })) };
    for (const bad of [unlinked, moved]) {
      expect(assess(bad, selected).failed).toBe(true);
      expect(assess(report, selected, bad).review.comparison?.entries[0]?.status).toBe(
        'unavailable'
      );
    }
    expect(
      identityGaps({ ...report, work: report.work.filter((w) => w !== first) }, selected).length
    ).toBeGreaterThan(0);
  });

  test('a warmup has no event and a sibling has no credit', async () => {
    const selected = cases.filter((row) => row.id === 'grid.commit');
    const report = await collect({ ...config, cases: selected, samples: 2, warmup: 1 });
    expect(report.actions.map((a) => a.kind)).toEqual(['grid.commit', 'grid.commit']);
    expect(assess(report, selected).failed).toBe(false);
  });

  test('a hidden listener or extra traversal fails at the owning caller', () => {
    for (const [id, counter] of [
      ['grid.inactive', 'notifications'],
      ['grid.commit', 'cells-indexed'],
    ] as const) {
      const action = result.actions.find((a) => a.kind === id)!;
      const work = result.work.map((w) =>
        w.action === action.id && w.counter === counter ? { ...w, count: w.count + 1 } : w
      );
      const bad = assess({ ...result, work }, cases, result);
      expect(bad.failed).toBe(true);
      expect(bad.diagnostics.join(' ')).toContain('--case ' + id);
      expect(bad.diagnostics.join(' ')).toContain('#');
      const warning = bad.review.comparison?.entries.find(
        (e) => e.case === id && e.counter === counter
      );
      expect(warning?.status).toBe('new-warning');
      const line = bad.diagnostics.find((line) => line.startsWith('new-warning ' + id + ' '));
      expect(line).toContain(
        `${warning!.before} to ${warning!.after} delta 1 ${warning!.unit} limit ${warning!.limit}`
      );
      expect(line).toContain('callers ' + warning!.callers.join(' '));
      expect(line).toContain('--case ' + id);
    }
  });

  test('an incorrect value fails even at the exact count', () => {
    const wrong = assess(
      {
        ...result,
        cases: result.cases.map((c) => (c.case === 'grid.warm' ? { ...c, actual: 'stale' } : c)),
      },
      cases
    );
    expect(wrong.failed).toBe(true);
    expect(wrong.review.cases).toContainEqual({ case: 'grid.warm', reason: 'incorrect-result' });
  });

  test('a lost record cannot pass as a measured zero', () => {
    const work = result.work.slice(1);
    expect(() => assess({ ...result, work }, cases)).toThrow();
    const lossy = {
      ...result,
      work,
      loss: { events: 1, bytes: 500 },
      complete: false,
      gaps: ['lost-event' as const],
    };
    expect(assess(lossy, cases).failed).toBe(true);
  });
});

describe('baseline input', () => {
  test('a missing report keeps absolute checks, with an explicit gap', () => {
    const checked = assess(result, cases, readBaseline(dir, 'missing.json'));
    expect(checked.failed).toBe(false);
    expect(checked.diagnostics.join(' ')).toContain('missing-baseline');
    expect(checked.report.decisions.every((d) => d.baseline === 'unavailable')).toBe(true);
    const same = assess(result, cases, readBaseline(dir, 'base.json'));
    expect(same.report.decisions.every((d) => d.baseline === 'available' && d.delta === 0)).toBe(
      true
    );
    expect(checkReport(same.report).ok).toBe(true);
  });
  test('an untrusted report cannot inject output or select files outside the checkout', () => {
    const file = join(dir, 'bad.json');
    writeFileSync(file, JSON.stringify({ ...result, privateText: 'untrusted' }));
    symlinkSync(file, join(dir, 'link.json'));
    for (const input of ['bad.json', 'link.json', '../base.json', file, 'base.js']) {
      expect(() => readBaseline(dir, input)).toThrow();
    }
    truncateSync(file, REPORT_LIMITS.bytes * 2 + 1);
    expect(() => readBaseline(dir, 'bad.json')).toThrow();
  });
});
