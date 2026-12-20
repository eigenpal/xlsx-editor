// input.connected, server tasks 5.1, 5.5 and 8.4. Measure the mounted core with the action
// harness. Keep delivery waits and the injected handler hold separate from the work they delay.
// The accessible grid shares the painted layout. An external observer must still check pixels,
// caret geometry and independently scheduled keyboard input in both adapters.
import { strict as assert } from 'node:assert';
import {
  connectEditor,
  connectedResultsOf,
} from '../../../packages/core/src/editor/connected-editor';
import { englishText } from '../../../packages/core/src/editor/english';
import { hostMessage } from '../../../packages/core/src/editor/connection/validate';
import type { PageMessage } from '../../../packages/core/src/editor/connection/types';
import { ActionHarness, measureAction } from '../action-cases/harness';
import { sample } from './report';
import { Trace } from './trace';
import { checkJoined } from './check';
import { distant, session, type Variant } from './session';

type Session = Awaited<ReturnType<typeof session>>;
type Sample = ReturnType<typeof sample>;
// Each handoff closes its own span before the next one opens. An input may arrive
// between these handoffs. Recording all spans at the final paint would lose that order.
function manualSpans(
  report: Sample,
  action: number,
  paused: boolean
): NonNullable<Trace['boundary']> {
  const next = report.begin;
  let span = next(action, 'requests');
  const expected = [
    'arrive',
    'admit',
    'execute',
    'publish',
    'reply',
    'current',
    'encode',
    'decode',
    'layout',
  ];
  return (step, count) => {
    assert.equal(step, expected.shift(), 'calculation handoff');
    if (step === 'admit' && !paused) return;
    const cause = span.end(count);
    if (step === 'layout') return;
    const counters = {
      arrive: 'attempts',
      admit: 'holds',
      execute: 'evaluations',
      publish: 'publications',
      reply: 'replies',
      current: 'views',
      encode: 'decoded-pages',
      decode: 'result-layouts',
    } as const;
    span = next(action, counters[step], cause);
  };
}

// The same observer checks the real delayed page and the small faulty reader in the test.
export async function checkLate(probe: {
  identity(): object | undefined;
  current(): boolean;
  acknowledged(): boolean;
  deliver(): Promise<void>;
}) {
  const before = probe.identity();
  assert(before && probe.current() && !probe.acknowledged(), 'before late delivery');
  await probe.deliver();
  assert(before === probe.identity(), 'stale publication');
  assert(probe.current(), 'stale display');
  assert(!probe.acknowledged(), 'stale acknowledgement');
}

async function exercise(
  h: ActionHarness,
  s: Session,
  report: Sample,
  variant: Variant,
  trace: Trace
) {
  const { editor } = h;
  const { phase, wire, host } = s;
  const cell = (ref: string) => h.host.querySelector('[data-cell="' + ref + '"]');
  const current = (ref: string, text: string) =>
    cell(ref)?.textContent === text && !cell(ref)?.hasAttribute('data-stale');
  const stale = () =>
    ['D2', 'D4'].every(
      (ref) =>
        cell(ref)?.getAttribute('data-stale') === '1' &&
        cell(ref)?.textContent === englishText('grid.staleNoResult')
    );
  const results = () => connectedResultsOf(editor);
  const acks = new Set<number>();
  type Span = ReturnType<Sample['begin']>;
  let active = report.root;
  let command: Span | undefined, receipt: Span | undefined, pending: Span | undefined;
  let heldPage: Span | undefined;
  const counts = {
    views: 0,
    pages: 0,
    cells: 0,
    receipts: 0,
    releases: 0,
    commands: 0,
    requests: 0,
    errors: 0,
  };
  const held: PageMessage[] = [];
  let hold = false;
  await h.warm();
  const open = await h.open(s.workbook);
  assert.equal(open.cellsIndexed, 14);
  assert.equal(s.summary.evaluations, 0);
  const binding = connectEditor(editor, {
    scheduler: s.timers,
    followViewport: true,
    transport: {
      send(m) {
        trace.send(m, active);
        if (m.kind === 'view') {
          counts.views++;
          const r = m.range;
          if ((r.bottom - r.top + 1) * (r.right - r.left + 1) > 8192) counts.errors++;
        }
        if (m.kind === 'page-ack') {
          if (acks.has(m.viewId) || m.sequence !== 0) counts.errors++;
          acks.add(m.viewId);
        }
        if (m.kind === 'release-view') counts.releases++;
        if (m.kind === 'command') {
          counts.commands++;
          assert(command, 'unexpected command');
          const sent = command.end();
          command = undefined;
          receipt = report.begin(active, 'receipts', sent);
          pending = report.begin(active, 'pending-layouts', sent);
        }
        if (m.kind === 'calculate') counts.requests++;
        wire.send(m);
      },
    },
  });
  assert(binding.ok, 'binding');
  const conn = binding.connection;
  const state = () => conn.state().connection;
  const until = async (ready: () => boolean) => {
    for (let i = 0; i < 32; i++) {
      await host.exec.flush();
      trace.check();
      if (ready()) return;
    }
    throw Error('missing delivery');
  };
  await wire.open({
    channelUp: () => conn.channelUp(),
    channelDown: () => conn.channelDown(),
    receive(raw) {
      trace.capture(() => {
        const m = hostMessage(raw);
        if (!m) {
          counts.errors++;
          return;
        }
        trace.receive(m);
        if (m.kind === 'receipt') {
          counts.receipts++;
          if (
            m.duplicate ||
            m.receipt.outcome !== 'accepted' ||
            m.receipt.requestId !== counts.receipts ||
            m.receipt.baseRevision !== counts.receipts ||
            m.receipt.revision !== counts.receipts + 1
          )
            counts.errors++;
        }
        if (m.kind === 'page') {
          counts.pages++;
          counts.cells += m.cells.length;
          if (!m.last || m.sequence !== 0 || m.viewId !== counts.views) counts.errors++;
          if (hold) {
            heldPage = report.begin(active, 'held-pages');
            trace.delivery({ kind: 'held', view: m.viewId, run: m.runId, sequence: m.sequence });
            held.push(m);
            return;
          }
          trace.boundary?.('decode');
        }
        if (m.kind === 'refused' || m.kind === 'denied' || m.kind === 'view-refused')
          counts.errors++;
        let accepted: Span | undefined;
        if (m.kind === 'receipt') {
          assert(receipt, 'unmatched receipt');
          accepted = report.begin(active, 'accepted-layouts', receipt.end());
          receipt = undefined;
        }
        if (m.kind === 'calculation' && m.state === 'current') trace.boundary?.('current');
        conn.receive(raw);
        if (m.kind === 'receipt') {
          h.paint();
          accepted!.end();
          if (!stale() || results()?.current || !current('B2', counts.receipts === 1 ? '4' : '6'))
            counts.errors++;
        }
        if (m.kind === 'calculation' && m.state === 'current') {
          h.paint();
          if (!stale() || results()?.current) counts.errors++;
        }
        if (m.kind === 'page') {
          h.paint();
          trace.boundary?.('layout');
        }
      });
    },
  });
  h.paint();
  await until(() => state().view === 'current');
  assert(current('D4', '31') && state().calculation === 'stored', 'stored value');
  assert.equal(phase.attempts, 0);
  const edit = async (revision: number, value: string, previous: string) => {
    const action = report.start('keyboard.enter', revision - 1);
    editor.select({ row: 1, col: 1 });
    active = action;
    const draft = report.begin(action, 'drafts');
    h.key(h.scroller, value);
    const input = h.input;
    input.value = value;
    input.dispatchEvent(new h.win.Event('input', { bubbles: true }) as unknown as Event);
    h.paint();
    assert(
      editor.snapshot().editText === value &&
        input.value === value &&
        input.selectionStart === 1 &&
        input.selectionEnd === 1 &&
        input.ownerDocument.activeElement === input,
      'draft'
    );
    command = report.begin(action, 'commands', draft.end());
    h.key(input, 'Enter');
    h.paint();
    assert(pending, 'missing send');
    pending.end();
    pending = undefined;
    assert(
      current('B2', previous) &&
        stale() &&
        state().pending === 1 &&
        conn.state().mirrorRevision === revision - 1 &&
        !results()?.current,
      'pending layout'
    );
    await until(() => state().revision === revision && state().view === 'current');
    assert(
      !receipt &&
        current('B2', value) &&
        stale() &&
        state().pending === 0 &&
        state().calculation === 'stale' &&
        conn.state().mirrorRevision === revision &&
        phase.attempts === revision - 1 &&
        host.workers[0].counters().confirms === revision - 1,
      'receipt'
    );
    active = report.root;
    report.end(action);
    return action;
  };
  async function calculate(revision: number, line: string, total: string, edit?: number) {
    const action = report.start('calculate.manual', revision, edit);
    const prior = phase.evaluations;
    active = action;
    trace.boundary = manualSpans(report, action, revision === 2);
    assert(conn.calculate().ok, 'calculate');
    if (revision === 2) {
      await until(() => phase.waiting && state().calculation === 'calculating');
      assert(stale() && editor.snapshot().activeCell?.ref === 'B3', 'before key');
      report.next(action);
      const key = report.start('keyboard.next', revision);
      const keySpan = report.begin(key, 'keys');
      h.key(h.scroller, 'ArrowRight');
      h.paint();
      assert(editor.snapshot().activeCell?.ref === 'C3' && phase.waiting && stale(), 'next key');
      keySpan.end();
      report.end(key);
      // A test clock holds the second worker, without delaying the browser or queuing the key.
      await host.advance(17);
      s.resume();
    }
    await until(() => results()?.current === true && results()?.revision === revision);
    assert(
      current('D2', line) &&
        current('D3', '21') &&
        current('D4', total) &&
        results()?.runId === revision &&
        !editor.snapshot().stale &&
        phase.attempts === revision &&
        phase.publications === revision &&
        phase.revision === revision &&
        phase.sequence === revision,
      'calculated values'
    );
    const evaluations = phase.evaluations - prior;
    assert.equal(evaluations, revision === 1 ? 3 : 2);
    trace.boundary = undefined;
    active = report.root;
    report.end(action);
    return action;
  }
  await calculate(1, '10', '31');
  const earlier = await calculate(2, '20', '41', await edit(2, '4', '2'));
  assert.equal(editor.snapshot().activeCell?.ref, 'C3');
  const end = distant[variant];
  const jump = measureAction(h, () => editor.select({ row: end.row, col: end.col }));
  assert(jump.sheetIndexes === 0 && jump.rowsMeasured === 0 && jump.rowsCached === 0, 'jump work');
  await until(() => state().view === 'current' && counts.pages === 5);
  assert(current(end.ref, '91') && !cell('D4'), 'distant value');
  assert.equal(phase.attempts, 2);
  // Delay one actual decoded result at the client boundary. The transport remains ordered.
  const delayed = report.start('viewport.return', 2, earlier);
  active = delayed;
  hold = true;
  editor.select({ row: 1, col: 1 });
  h.paint();
  await until(() => held.length === 1);
  hold = false;
  const page = held.pop()!;
  const old = page.cells.find((c) => c.row === 3 && c.col === 3);
  assert(
    page.revision === 2 &&
      page.runId === 2 &&
      old?.state === 'current' &&
      old.text === '41' &&
      stale(),
    'held result'
  );
  await calculate(3, '30', '51', await edit(3, '6', '4'));
  assert(heldPage, 'no held result');
  const heldSpan = heldPage.end();
  let notifications = 0;
  const stop = conn.subscribe(() => notifications++);
  const rejection = report.begin(delayed, 'rejected-pages', heldSpan);
  try {
    await checkLate({
      identity: () => results()?.identity,
      current: () => results()?.current === true && current('D4', '51'),
      acknowledged: () => acks.has(page.viewId),
      async deliver() {
        conn.receive(page);
        h.paint();
        trace.delivery({
          kind: 'rejected',
          view: page.viewId,
          run: page.runId,
          sequence: page.sequence,
        });
        rejection.end();
        await host.exec.flush();
      },
    });
  } finally {
    stop();
  }
  trace.check();
  assert.equal(notifications, 0);
  report.end(delayed);
  assert(
    state().phase === 'online' &&
      !state().error &&
      !state().heldPages &&
      !state().pendingBytes &&
      conn.state().unconfirmed.length === 0 &&
      !conn.state().refusal,
    'connection state'
  );
  assert.deepEqual(counts, {
    views: 8,
    pages: 8,
    cells: 92,
    receipts: 2,
    releases: 7,
    commands: 2,
    requests: 3,
    errors: 0,
  });
  assert.equal(acks.size, 7);
  const worker = host.workers[0].counters();
  const runs = host.events.filter(
    (e) => e.kind === 'operation-began' && e.command === 'calculate'
  ).length;
  assert(
    runs === 3 &&
      phase.deliveries === 3 &&
      phase.reused === 2 &&
      phase.errors === 0 &&
      !phase.faults &&
      !phase.warmRebuilds,
    'calculation counts'
  );
  assert(
    worker.views === counts.views &&
      worker.cellsSent === counts.cells &&
      worker.pageBytes > 0 &&
      !worker.viewRefusals &&
      worker.writes === 2 &&
      worker.prepared === 2 &&
      !worker.duplicates &&
      !worker.writeFaults,
    'writer work'
  );
  const { root, work } = report;
  work(root, 'page-bytes', worker.pageBytes);
  work(root, 'cells', worker.cellsSent);
  work(root, 'pages', counts.pages);
  work(root, 'page-acks', acks.size);
  work(root, 'notifications', notifications);
  work(root, 'reused', phase.reused);
  work(root, 'errors', phase.errors);
  work(root, 'warm-rebuilds', phase.warmRebuilds);
  work(root, 'cells-looked-up', jump.layoutLooked);
  conn.disconnect();
}

export async function runJoined(variant: Variant = 'sparse') {
  const trace = new Trace();
  const s = await session(variant, undefined, trace);
  const report = sample(variant, s.digest, trace.clock);
  try {
    try {
      const h = await ActionHarness.create();
      try {
        await exercise(h, s, report, variant, trace);
      } finally {
        await h.close();
      }
    } finally {
      await s.close();
    }
    const c = s.counters();
    assert(
      c.channels === 1 &&
        c.channelsClosed === 1 &&
        !c.refused &&
        !c.overflows &&
        c.delivered === 20 &&
        !s.transfer.pending &&
        !s.transfer.held &&
        s.transfer.sendBytes > 0 &&
        s.transfer.replyBytes > 0,
      'transport'
    );
    report.work(report.root, 'reply-bytes', s.transfer.replyBytes);
    report.work(report.root, 'send-bytes', s.transfer.sendBytes);
    const record = {
      report: report.finish(),
      trace: trace.finish(s.host.events, s.host.supervisor.records()),
    };
    checkJoined(record);
    return record;
  } finally {
    report.dispose();
  }
}

export async function runConnected(variant: Variant = 'sparse') {
  return (await runJoined(variant)).report;
}

if (import.meta.main) {
  const joined = process.argv[2] === '--joined';
  if (process.argv.length !== (joined ? 3 : 2)) throw Error('unexpected arguments');
  const result = await runJoined();
  console.log(JSON.stringify(joined ? result : result.report));
}
