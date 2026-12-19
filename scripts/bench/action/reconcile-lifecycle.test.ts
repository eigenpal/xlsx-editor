// The lifecycle, cause, sequence and cache event rules of the arithmetic check (`reconcile.ts`),
// after diagnostics.md, "Evidence a developer or agent can read": an unpaired event, an
// unexplained sequence gap or a duplicate span invalidates the measurement, and shared and
// deferred work links to each contributor. Each fault keeps a valid shape, so only the
// arithmetic can refuse it. Each rule has a positive control from the real producers: the
// collector, the report kit of `../action-report/` and the runner of `../action-runner/`.

import { beforeAll, describe, expect, test } from 'bun:test';
import { generateReport } from '../action-report/report-kit.ts';
import { FIXTURES, catalog } from '../action-runner/catalog.ts';
import { collect } from '../action-runner/record.ts';
import { createActionCollector, type ActionCollector } from './collector.ts';
import { checkReport, reconcile } from './reconcile.ts';
import type { ActionReport } from './schema.ts';
import { RUN, knownReport } from './test-support.ts';
import { validateReport } from './validate.ts';

// Plain writable data, as a reader receives it from a file.
type Loose = Record<string, any>;
const plain = (r: ActionReport): Loose => JSON.parse(JSON.stringify(r)) as Loose;

/** A collector on an injected clock, with the default bounds or `maxEvents`. */
const collector = (maxEvents?: number): ActionCollector => {
  let t = 0;
  return createActionCollector({ run: RUN, clock: () => (t += 1), maxEvents });
};

const passes = (r: unknown): void => expect(checkReport(r)).toEqual({ ok: true, errors: [] });

/** Requires a valid shape, and an arithmetic refusal that matches `rule`. */
const refuses = (r: Loose, rule: RegExp): void => {
  expect(validateReport(r).ok).toBe(true);
  const result = reconcile(r as ActionReport);
  expect(result.ok).toBe(false);
  expect(result.errors.join('\n')).toMatch(rule);
};

/** The highest sequence number of a report. */
const lastSeq = (r: Loose): number =>
  Math.max(...[...r.work, ...r.cache, ...r.lifecycle].map((x: Loose) => x.seq as number));

describe('legitimate concurrent, shared and deferred work passes', () => {
  test('a span that stays open after its action ends keeps its later work', () => {
    const c = collector();
    const a = c.startAction('grid.commit');
    const s = c.openSpan(a, { owner: 'layout', caller: 'layout.deferred', phase: 'deferred' });
    c.endAction(a, 'completed');
    c.work(s, 'rows', 'row', 3);
    c.closeSpan(s, 'published');
    passes(c.report());
  });

  test('a continuation after the end of its action names a cause in the action, also in a chain', () => {
    const c = collector();
    const a = c.startAction('grid.commit');
    const edit = c.openSpan(a, { owner: 'store', caller: 'store.transact', phase: 'transact' });
    c.work(edit, 'cells', 'cell', 2);
    c.closeSpan(edit);
    c.endAction(a, 'completed');
    const layout = c.openSpan(a, {
      owner: 'layout',
      caller: 'layout.deferred',
      phase: 'deferred',
      causes: [edit],
    });
    c.work(layout, 'rows', 'row', 1);
    c.closeSpan(layout);
    const paint = c.openSpan(a, {
      owner: 'layout',
      caller: 'layout.paint',
      phase: 'paint',
      causes: [layout],
    });
    c.work(paint, 'cells', 'cell', 4);
    c.closeSpan(paint, 'published');
    passes(c.report());
  });

  test('work of a new action caused by a span of an ended action, with contributors', () => {
    const c = collector();
    const first = c.startAction('grid.commit');
    const s1 = c.openSpan(first, { owner: 'store', caller: 'store.transact', phase: 'transact' });
    c.closeSpan(s1);
    c.endAction(first, 'completed');
    const second = c.startAction('grid.select', { contributors: [first] });
    const s2 = c.openSpan(second, {
      owner: 'layout',
      caller: 'layout.window',
      phase: 'layout',
      causes: [s1],
    });
    c.work(s2, 'rows', 'row', 1);
    c.closeSpan(s2, 'superseded', second);
    c.endAction(second, 'completed', s2);
    passes(c.report());
  });

  test('interleaved spans of two open actions and a child action', () => {
    const c = collector();
    const a = c.startAction('grid.commit');
    const b = c.startAction('grid.select');
    const sa = c.openSpan(a, { owner: 'store', caller: 'store.transact', phase: 'transact' });
    const sb = c.openSpan(b, { owner: 'editor', caller: 'editor.select', phase: 'input' });
    const child = c.startAction('grid.commit', { parent: a });
    const sc = c.openSpan(child, {
      owner: 'store',
      caller: 'store.facts',
      phase: 'facts',
      causes: [sa, sb],
    });
    c.work(sb, 'calls', 'call', 1);
    c.work(sa, 'cells', 'cell', 1);
    c.work(sc, 'cells', 'cell', 1, { read: 'store.sheet-index' });
    c.work(sc, 'builds', 'build', 1, { read: 'store.sheet-facts' });
    for (const s of [sc, sb, sa]) c.closeSpan(s);
    c.endAction(child, 'completed');
    c.endAction(b, 'completed');
    c.endAction(a, 'completed');
    passes(c.report());
  });

  test('a lossy report keeps its continuations and stays consistent', () => {
    const c = collector(6);
    const a = c.startAction('grid.commit');
    const spans = [0, 1, 2].map((i) =>
      c.openSpan(a, {
        owner: 'store',
        caller: 'store.transact',
        phase: 'transact',
        causes: i === 0 ? [] : [i - 1],
      })
    );
    c.endAction(a, 'completed');
    const late = c.openSpan(a, {
      owner: 'layout',
      caller: 'layout.deferred',
      phase: 'deferred',
      causes: [spans[2]!],
    });
    for (const s of [...spans, late]) {
      c.work(s, 'cells', 'cell', 1);
      c.closeSpan(s);
    }
    const r = c.report();
    expect(r.loss.events).toBeGreaterThan(0);
    passes(r);
  });

  test('every report kit shape passes', () => {
    for (const open of [undefined, 'action', 'span'] as const) passes(generateReport({ open }));
    passes(
      generateReport({
        cases: [
          {
            case: 'grid.commit',
            work: [
              {
                owner: 'store',
                caller: 'store.transact',
                phase: 'index',
                read: 'store.sheet-index',
                counter: 'builds',
                unit: 'build',
                count: () => 1,
              },
            ],
            child: [
              {
                owner: 'store',
                caller: 'store.deferred-facts',
                phase: 'facts',
                read: 'store.sheet-index',
                counter: 'cells',
                unit: 'cell',
                count: () => 2,
              },
            ],
          },
        ],
      })
    );
  });
});

describe('real emitted evidence passes', () => {
  const reports: ActionReport[] = [];
  beforeAll(async () => {
    const fixture = [...FIXTURES.keys()][0]!;
    for (const instrumentation of ['events', 'counters'] as const)
      reports.push(
        await collect({
          fixture,
          seed: 7,
          samples: 2,
          warmup: 0,
          revision: 'worktree',
          instrumentation,
          cases: catalog(fixture),
        })
      );
  });

  test('each runner report of each instrumentation mode', () => {
    expect(reports).toHaveLength(2);
    for (const r of reports) {
      expect(r.work.length).toBeGreaterThan(0);
      passes(r);
    }
  });

  test('the dispatch spans of a traced report chain their causes inside one action', () => {
    const r = plain(reports[0]!);
    const traced = r.work.filter((w: Loose) => w.counter === 'dispatches');
    expect(traced.some((w: Loose) => w.causes.length > 0)).toBe(true);
  });

  test('a moved, a forward and a self cause in real evidence are refused', () => {
    const moved = plain(reports[0]!);
    const target = moved.work.find((w: Loose) => w.counter === 'rows-measured')!;
    for (const w of moved.work) if (w.action === target.action) w.span = target.span;
    refuses(moved, /changes its owner, caller, phase, mode or causes/);
    const forward = plain(reports[0]!);
    for (const w of forward.work) w.causes = [99_999];
    refuses(forward, /cause 99999 did not open before it/);
    const self = plain(reports[0]!);
    const first = self.work[0]!;
    for (const w of self.work) if (w.span === first.span) w.causes = [first.span];
    refuses(self, /did not open before it/);
  });

  test('an action end moved before its first span is refused in real evidence', () => {
    const r = plain(reports[0]!);
    const action = r.actions[1]!;
    const l = r.lifecycle as Loose[];
    const endAt = l.findIndex(
      (x) => x.action === action.id && x.span === null && x.state !== 'started'
    );
    const end = l.splice(endAt, 1)[0]!;
    const first = l.findIndex((x) => x.action === action.id && x.span !== null);
    // Renumber the records between the new and the old place of the end, keeping the order.
    const from = l[first]!.seq as number;
    for (const x of [...r.work, ...r.cache, ...l] as Loose[])
      if (x.seq >= from && x.seq < end.seq) x.seq += 1;
    end.seq = from;
    end.at = action.start;
    action.end = action.start;
    l.splice(first, 0, end);
    refuses(r, /starts after its action ended, with no cause in it/);
  });

  test('a first response after the end of its action is refused', () => {
    const r = plain(reports[0]!);
    r.actions[1].firstResponse = r.actions[1].end + 100_000;
    refuses(r, /first response after its end/);
  });
});

describe('the lifecycle refuses impossible spans', () => {
  test('a span that starts after its action ended, with no cause or a cause elsewhere', () => {
    const build = (cause: 'none' | 'other'): Loose => {
      const c = collector();
      const other = c.startAction('grid.select');
      const so = c.openSpan(other, { owner: 'editor', caller: 'editor.select', phase: 'input' });
      const a = c.startAction('grid.commit');
      c.endAction(a, 'completed');
      const late = c.openSpan(a, {
        owner: 'layout',
        caller: 'layout.deferred',
        phase: 'deferred',
        causes: cause === 'other' ? [so] : [],
      });
      // A later continuation of a refused span is refused too.
      const next = c.openSpan(a, {
        owner: 'layout',
        caller: 'layout.paint',
        phase: 'paint',
        causes: [late],
      });
      c.work(late, 'rows', 'row', 1);
      c.work(next, 'cells', 'cell', 1);
      for (const s of [next, late, so]) c.closeSpan(s);
      c.endAction(other, 'completed');
      return plain(c.report());
    };
    for (const kind of ['none', 'other'] as const) {
      const r = build(kind);
      const result = reconcile(r as ActionReport);
      expect(result.errors.filter((e) => /starts after its action ended/.test(e))).toHaveLength(2);
    }
  });

  test('a span that starts before its action', () => {
    const r = plain(knownReport());
    const l = r.lifecycle as Loose[];
    const [start, span] = [l[0]!, l[1]!];
    [start.seq, span.seq] = [span.seq, start.seq];
    [l[0], l[1]] = [span, start];
    refuses(r, /starts before its action/);
  });

  test('a span start whose cause differs from the first cause of its work', () => {
    const c = collector();
    const a = c.startAction('grid.commit');
    const s1 = c.openSpan(a, { owner: 'store', caller: 'store.transact', phase: 'transact' });
    const s2 = c.openSpan(a, {
      owner: 'layout',
      caller: 'layout.window',
      phase: 'layout',
      causes: [s1],
    });
    c.work(s2, 'rows', 'row', 1);
    c.closeSpan(s2);
    c.closeSpan(s1);
    c.endAction(a, 'completed');
    const r = plain(c.report());
    passes(r);
    const start = (r.lifecycle as Loose[]).find((x) => x.span === s2 && x.state === 'started')!;
    start.cause = null;
    refuses(r, /starts with another cause than its work/);
  });

  test('a lifecycle cause that names nothing that started before it', () => {
    const r = plain(knownReport());
    (r.lifecycle as Loose[]).at(-1)!.cause = 99_999;
    refuses(r, /cause 99999 did not start before it/);
  });

  test('an action start that names another parent, and a later parent or contributor', () => {
    const c = collector();
    const a = c.startAction('grid.commit');
    c.endAction(a, 'completed');
    const b = c.startAction('grid.commit', { parent: a });
    c.endAction(b, 'completed');
    const base = c.report();
    passes(base);
    const wrongCause = plain(base);
    (wrongCause.lifecycle as Loose[]).find((x) => x.action === 1 && x.state === 'started')!.cause =
      null;
    refuses(wrongCause, /names another parent/);
    const later = plain(base);
    later.actions[0].parent = 1;
    refuses(later, /actions\[0\]: unknown parent/);
    const contributor = plain(base);
    contributor.actions[0].contributors = [0];
    refuses(contributor, /actions\[0\]: unknown contributor/);
  });

  test('a span whose work records disagree on their caller', () => {
    const r = plain(knownReport());
    r.work[1].caller = 'layout.window';
    refuses(r, /span 0 changes its owner, caller, phase, mode or causes/);
  });
});

describe('the sequence and the totals refuse impossible counts', () => {
  test('a list whose sequence numbers go back', () => {
    const r = plain(knownReport());
    const [a, b] = [r.work[0]!, r.work[1]!];
    r.work[0] = b;
    r.work[1] = a;
    refuses(r, /work \d+: its sequence number does not increase/);
  });

  test('a sequence that starts at 1 with no loss', () => {
    const r = plain(knownReport());
    for (const x of [...r.work, ...r.cache, ...r.lifecycle] as Loose[]) x.seq += 1;
    refuses(r, /sequence gap at 0/);
  });

  test('a lossy report with a sequence number past the kept and lost records', () => {
    const c = collector(2);
    const a = c.startAction('grid.commit');
    const s = c.openSpan(a, { owner: 'store', caller: 'store.transact', phase: 'transact' });
    c.work(s, 'cells', 'cell', 1);
    c.closeSpan(s);
    c.endAction(a, 'completed');
    const r = plain(c.report());
    passes(r);
    const kept = r.work.length + r.cache.length + r.lifecycle.length;
    (r.lifecycle as Loose[]).at(-1)!.seq = kept + r.loss.events + 5;
    refuses(r, /past the kept and the lost records/);
  });

  test('a total that passes the safe integers', () => {
    const r = plain(knownReport());
    const s = r.caches[0]!;
    s.hits = Number.MAX_SAFE_INTEGER;
    s.requests = Number.MAX_SAFE_INTEGER;
    refuses(r, /passes the safe integers/);
  });

  test('a duplicate sequence number across lists', () => {
    const r = plain(knownReport());
    r.cache[0].seq = r.work[0].seq;
    refuses(r, /duplicate sequence number/);
    expect(lastSeq(r)).toBeGreaterThan(0);
  });
});

describe('the cache events refuse totals that disagree', () => {
  const cache = (edit: (r: Loose) => void, rule: RegExp): void => {
    const r = plain(knownReport());
    edit(r);
    refuses(r, rule);
  };
  test('a changed miss reason', () =>
    cache((r) => (r.cache[0].reason = 'changed-input'), /disagree with the miss reasons/));
  test('a hit turned into a refusal, with the summary moved to bypasses', () =>
    cache((r) => {
      r.cache.at(-1).outcome = 'refusal';
      r.caches[0].hits = 0;
      r.caches[0].bypasses = 1;
    }, /disagree with the outcome totals/));
  test('swapped bypass and refusal totals', () =>
    cache((r) => {
      r.cache.at(-1).outcome = 'bypass';
      r.caches[0].hits = 0;
      r.caches[0].refusals = 1;
    }, /disagree with the outcome totals/));
  test('a charge with no method, and charges past the summary', () => {
    cache((r) => {
      r.cache.at(-1).chargedBytes = 50_000;
      r.cache.at(-1).releasedBytes = 60_000;
    }, /a charge with no charge method/);
    cache((r) => {
      r.cache.at(-1).chargeMethod = 'structural-v1';
      r.cache.at(-1).chargedBytes = 50_000;
    }, /charge or release more bytes than the summary/);
  });
  test('more entries admitted than builds completed', () =>
    cache(
      (r) => (r.caches[0].entries = r.caches[0].admitted = 50_000),
      /more entries admitted than builds completed/
    ));
  test('a join on another input or generation', () => {
    cache((r) => (r.cache[1].input = 99_999), /a join with no earlier miss/);
    cache((r) => (r.cache[1].generation = 2), /a join with no earlier miss/);
  });
  test('a charge within the summary, with its method, passes', () => {
    const r = plain(knownReport());
    r.cache.at(-1).chargeMethod = 'structural-v1';
    r.cache.at(-1).chargedBytes = 400;
    passes(r);
  });
  test('a summary cannot drop its charge method', () =>
    cache((r) => (r.caches[0].chargeMethod = null), /charge without a method/));
});
