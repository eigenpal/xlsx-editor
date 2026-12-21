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
import { distant, session, type Variant } from './session';

type Session = Awaited<ReturnType<typeof session>>;
type Sample = ReturnType<typeof sample>;
const now = () => performance.now();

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

async function exercise(h: ActionHarness, s: Session, report: Sample, variant: Variant) {
  const { editor } = h;
  const { phase, wire, transfer, host } = s;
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
  const t = { sent: 0, receipt: 0, accepted: 0, current: 0, encoded: 0, decoded: 0, layout: 0 };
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
  let heldAt = 0;
  await h.warm();
  const open = await h.open(s.workbook);
  assert.equal(open.cellsIndexed, 14);
  assert.equal(s.summary.evaluations, 0);
  const binding = connectEditor(editor, {
    scheduler: s.timers,
    followViewport: true,
    transport: {
      send(m) {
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
          t.sent = now();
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
      if (ready()) return;
    }
    throw Error('missing delivery');
  };
  await wire.open({
    channelUp: () => conn.channelUp(),
    channelDown: () => conn.channelDown(),
    receive(raw) {
      const decoded = now();
      const m = hostMessage(raw);
      if (!m) {
        counts.errors++;
        return;
      }
      if (m.kind === 'receipt') {
        t.receipt = decoded;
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
          heldAt = decoded;
          held.push(m);
          return;
        }
        t.encoded = transfer.encodedAt;
        t.decoded = decoded;
      }
      if (m.kind === 'refused' || m.kind === 'denied' || m.kind === 'view-refused') counts.errors++;
      conn.receive(raw);
      if (m.kind === 'receipt') {
        h.paint();
        t.accepted = now();
        if (!stale() || results()?.current || !current('B2', counts.receipts === 1 ? '4' : '6'))
          counts.errors++;
      }
      if (m.kind === 'calculation' && m.state === 'current') {
        t.current = decoded;
        h.paint();
        if (!stale() || results()?.current) counts.errors++;
      }
      if (m.kind === 'page') {
        h.paint();
        t.layout = now();
      }
    },
  });
  h.paint();
  await until(() => state().view === 'current');
  assert(current('D4', '31') && state().calculation === 'stored', 'stored value');
  assert.equal(phase.attempts, 0);
  const edit = async (revision: number, value: string, previous: string) => {
    const action = report.start('keyboard.enter', revision - 1);
    editor.select({ row: 1, col: 1 });
    const start = now();
    h.key(h.scroller, value);
    const input = h.input;
    input.value = value;
    input.dispatchEvent(new h.win.Event('input', { bubbles: true }) as unknown as Event);
    h.paint();
    const draft = now();
    assert(
      editor.snapshot().editText === value &&
        input.value === value &&
        input.selectionStart === 1 &&
        input.selectionEnd === 1 &&
        input.ownerDocument.activeElement === input,
      'draft'
    );
    const cause = report.work(action, 'drafts', 1, draft - start);
    const enter = now();
    h.key(input, 'Enter');
    h.paint();
    const pending = now();
    assert(
      t.sent >= enter &&
        t.sent <= pending &&
        current('B2', previous) &&
        stale() &&
        state().pending === 1 &&
        conn.state().mirrorRevision === revision - 1 &&
        !results()?.current,
      'pending layout'
    );
    const send = report.work(action, 'commands', 1, t.sent - enter, cause);
    report.work(action, 'pending-layouts', 1, pending - enter, send);
    await until(() => state().revision === revision && state().view === 'current');
    assert(
      t.receipt >= pending &&
        current('B2', value) &&
        stale() &&
        state().pending === 0 &&
        state().calculation === 'stale' &&
        conn.state().mirrorRevision === revision &&
        phase.attempts === revision - 1 &&
        host.workers[0].counters().confirms === revision - 1,
      'receipt'
    );
    const receipt = report.work(action, 'receipts', 1, t.receipt - t.sent, send);
    report.work(action, 'accepted-layouts', 1, t.accepted - t.receipt, receipt);
    report.end(action);
    return action;
  };
  async function calculate(revision: number, line: string, total: string, edit?: number) {
    const action = report.start('calculate.manual', revision, edit);
    const prior = phase.evaluations;
    const start = now();
    assert(conn.calculate().ok, 'calculate');
    if (revision === 2) {
      await until(() => phase.waiting && state().calculation === 'calculating');
      assert(stale() && editor.snapshot().activeCell?.ref === 'B3', 'before key');
      report.next(action);
      const key = report.start('keyboard.next', revision);
      const dispatch = now();
      h.key(h.scroller, 'ArrowRight');
      h.paint();
      const shown = now();
      assert(editor.snapshot().activeCell?.ref === 'C3' && phase.waiting && stale(), 'next key');
      report.work(key, 'keys', 1, shown - dispatch);
      report.end(key);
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
    const hold = revision === 2 ? phase.began - phase.hold : 0;
    const request = report.work(action, 'requests', 1, phase.arrived - start);
    const admitted = revision === 2 ? phase.hold : phase.began;
    const wait = report.work(action, 'attempts', 1, admitted - phase.arrived, request);
    const began = revision === 2 ? report.work(action, 'holds', 1, hold, wait) : wait;
    const run = report.work(action, 'evaluations', evaluations, phase.handlerMs, began);
    const publication = report.work(
      action,
      'publications',
      1,
      phase.published - phase.began - phase.handlerMs,
      run
    );
    const notify = report.work(action, 'replies', 1, t.current - phase.published, publication);
    const view = report.work(action, 'views', 1, t.encoded - t.current, notify);
    const delivery = report.work(action, 'decoded-pages', 1, t.decoded - t.encoded, view);
    report.work(action, 'result-layouts', 1, t.layout - t.decoded, delivery);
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
  const heldSpan = report.work(delayed, 'held-pages', 1, now() - heldAt);
  let notifications = 0;
  const stop = conn.subscribe(() => notifications++);
  let elapsed = 0;
  try {
    await checkLate({
      identity: () => results()?.identity,
      current: () => results()?.current === true && current('D4', '51'),
      acknowledged: () => acks.has(page.viewId),
      async deliver() {
        const released = now();
        conn.receive(page);
        h.paint();
        elapsed = now() - released;
        await host.exec.flush();
      },
    });
  } finally {
    stop();
  }
  assert.equal(notifications, 0);
  report.work(delayed, 'rejected-pages', 1, elapsed, heldSpan);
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

export async function runConnected(variant: Variant = 'sparse') {
  const s = await session(variant);
  const report = sample(variant, s.digest);
  try {
    try {
      const h = await ActionHarness.create();
      try {
        await exercise(h, s, report, variant);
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
        s.transfer.sendBytes > 0 &&
        s.transfer.replyBytes > 0,
      'transport'
    );
    report.work(report.root, 'reply-bytes', s.transfer.replyBytes);
    report.work(report.root, 'send-bytes', s.transfer.sendBytes);
    return report.finish();
  } finally {
    report.dispose();
  }
}

if (import.meta.main) {
  if (process.argv.length !== 2) throw Error('unexpected arguments');
  console.log(JSON.stringify(await runConnected()));
}
