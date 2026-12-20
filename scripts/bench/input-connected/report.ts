// Use the action collector for timing and attribution. A forced layout is only a DOM
// observation. Keep firstResponse null until an external observer checks the pixels.
import { createActionCollector } from '../action/collector';
import { checkReport } from '../action/reconcile';
import type { Owner, Phase, Unit } from '../action/schema';
import type { Variant } from './session';

// Counter name, owner, caller, phase and unit are fixed before the first observation.
export const metrics = {
  drafts: ['editor', 'grid.input', 'draft', 'call'],
  commands: ['editor', 'grid.enter', 'dispatch', 'call'],
  'pending-layouts': ['editor', 'grid.pending', 'paint', 'call'],
  receipts: ['server', 'command.receipt', 'transfer', 'call'],
  'accepted-layouts': ['editor', 'grid.accepted', 'paint', 'call'],
  keys: ['editor', 'grid.arrow', 'input', 'key'],
  requests: ['editor', 'calculation.send', 'transfer', 'call'],
  attempts: ['server', 'calculation.start', 'dispatch', 'job'],
  holds: ['test', 'calculation.hold', 'deferred', 'job'],
  evaluations: ['formula-graph', 'calculation.handler', 'evaluate', 'formula'],
  publications: ['server', 'calculation.publish', 'notify', 'job'],
  replies: ['server', 'calculation.reply', 'transfer', 'call'],
  views: ['server', 'viewport.read', 'snapshot', 'call'],
  'decoded-pages': ['editor', 'transport.receive', 'transfer', 'call'],
  'result-layouts': ['editor', 'grid.result', 'paint', 'call'],
  'page-bytes': ['server', 'viewport.read', 'transfer', 'byte'],
  cells: ['server', 'viewport.read', 'transfer', 'cell'],
  pages: ['editor', 'transport.receive', 'transfer', 'call'],
  'page-acks': ['editor', 'transport.send', 'transfer', 'call'],
  'held-pages': ['test', 'transport.hold', 'deferred', 'call'],
  'rejected-pages': ['editor', 'transport.late', 'transfer', 'call'],
  notifications: ['editor', 'grid.late', 'notify', 'notification'],
  reused: ['formula-graph', 'calculation.handler', 'evaluate', 'formula'],
  errors: ['formula-graph', 'calculation.handler', 'evaluate', 'formula'],
  'warm-rebuilds': ['formula-graph', 'calculation.handler', 'index', 'build'],
  'cells-looked-up': ['layout', 'grid.jump', 'layout', 'cell'],
  'reply-bytes': ['server', 'transport.receive', 'transfer', 'byte'],
  'send-bytes': ['editor', 'transport.send', 'transfer', 'byte'],
} as const satisfies Record<string, readonly [Owner, string, Phase, Unit]>;

export function sample(variant: Variant, digest: string, clock: () => number) {
  const name = 'input.connected';
  // Timestamp the work and its lifecycle transition at the same boundary.
  let stamp: number | undefined;
  const collector = createActionCollector({
    clock: () => stamp ?? clock(),
    maxEvents: 512,
    maxBytes: 64 * 1024,
    run: {
      fixture: { id: 'connected.' + variant, digest },
      seed: 7,
      samples: 1,
      warmup: 0,
      revision: 'worktree',
      viewport: { width: 1400, height: 800 },
      instrumentation: 'events',
      profile: 'happy-dom',
      capabilities: ['calculation.manual'],
    },
  });
  const root = collector.startAction(name);
  const generations = new Map<number, number>();
  const callers = new Set<string>();
  function begin(action: number, counter: keyof typeof metrics, cause?: number) {
    const [owner, caller, phase, unit] = metrics[counter];
    callers.add(caller);
    const at = (stamp = clock());
    const span = collector.openSpan(action, {
      owner,
      generation: generations.get(action) ?? 0,
      caller,
      phase,
      mode: phase === 'draft' ? 'draft' : 'committed',
      causes: cause === undefined ? [] : [cause],
    });
    stamp = undefined;
    return {
      span,
      end(count = 1, timed = true) {
        stamp = clock();
        const durationMs = timed ? stamp - at : undefined;
        collector.work(span, counter, unit, count, { durationMs });
        collector.closeSpan(span);
        stamp = undefined;
        return span;
      },
    };
  }
  function work(action: number, counter: keyof typeof metrics, count: number) {
    return begin(action, counter).end(count, false);
  }
  function finish() {
    collector.endAction(root, 'completed');
    collector.addCase({
      case: name,
      adapter: 'core',
      route: 'keyboard.enter',
      state: 'editable',
      variant,
      callers: [...callers],
      checks: [
        'pending.layout',
        'receipt.applied',
        'manual.publication',
        'next.input',
        'late.page',
        'session.release',
      ],
      expected: 'newer-total',
      actual: 'newer-total',
      complete: true,
    });
    const report = collector.report();
    if (!report.complete || !checkReport(report).ok || JSON.stringify(report).length > 64 * 1024)
      throw new Error('incomplete evidence');
    return report;
  }
  return {
    root,
    begin,
    work,
    finish,
    start: (kind: string, revision: number, contributor?: number) => {
      const action = collector.startAction(kind, {
        parent: root,
        contributors: contributor === undefined ? [] : [contributor],
      });
      // Only local input revisions enter the action report.
      generations.set(action, revision);
      return action;
    },
    end: (id: number) => collector.endAction(id, 'completed'),
    next: (id: number) => collector.mark(id, 'nextInput'),
    dispose: () => collector.dispose(),
  };
}
