// A two-cell workbook in each real adapter. The view and a receipt arrive after the host
// replaces the workbook. All edits pass through the editor, including the accepted replacement.
// The fixture comes from files/fixtures.ts. See ECMA-376 Part 1, x:sheet (CT_Sheet, 18.2.19),
// x:c (CT_Cell, 18.3.1.4) and x:v (ST_Xstring, 18.3.1.96).
import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { turns } from '../supervisor/observe.ts';
import { connectEditor } from '../../../../packages/core/src/editor/connected-editor.ts';
import { editingOf } from '../../../../packages/core/src/editor/editing-registry.ts';
import { ConnectionController } from '../../../../packages/core/src/editor/connection/controller.ts';
import { InputBook } from '../../../../packages/core/src/editor/connection/inputs.ts';
import type {
  ClientMessage,
  InputSettlement,
  OpenedMessage,
  PageMessage,
  ReceiptMessage,
} from '../../../../packages/core/src/editor/connection/types.ts';
import { plainBook } from '../files/fixtures.ts';
import { installStoreSpy } from '../files/spies.ts';
import {
  Clock,
  detect,
  generation,
  observe,
  range,
  replacement,
  trials,
  type UI,
  type Observation,
} from './common.ts';
import { mount } from './mount.ts';
import { attachWatch } from './watch.ts';

const opened = (id = generation): OpenedMessage => ({
  kind: 'opened',
  generation: id,
  revision: 1,
  lastRequestId: 0,
  oldestRequestId: 0,
  receipts: [],
  calculation: 'stored',
});
const receipt = (id = generation): ReceiptMessage => ({
  kind: 'receipt',
  generation: id,
  duplicate: false,
  invalidation: { scope: 'workbook' },
  receipt: {
    requestId: 1,
    baseRevision: 1,
    revision: 2,
    outcome: 'accepted',
    contentDigest: 'd'.repeat(64),
  },
});
const page = (viewId: number, col: number, text: string): PageMessage => ({
  kind: 'page',
  generation,
  viewId,
  revision: 1,
  runId: 1,
  sequence: 0,
  last: true,
  bytes: 57,
  cells: [{ row: 0, col, state: 'stored', text }],
});

type Fault = 'none' | 'store' | 'client' | 'timer' | 'settlement' | 'release';

/** Observe the instances created by the connected editor. Restore every wrapper in finally. */
function owners(fault: Fault) {
  const controllers: ConnectionController[] = [];
  const books = new Set<InputBook>();
  const receipts: InputSettlement[] = [];
  const connect = ConnectionController.prototype.connect;
  const admit = InputBook.prototype.admit;
  const drain = InputBook.prototype.drain;
  ConnectionController.prototype.connect = function () {
    controllers.push(this);
    connect.call(this);
  };
  InputBook.prototype.admit = function (command, bytes) {
    books.add(this);
    return admit.call(this, command, bytes);
  };
  InputBook.prototype.drain = function () {
    const settled = drain.call(this);
    if (fault === 'settlement' && settled[0]?.outcome === 'disposed') settled.pop();
    receipts.push(...settled);
    return settled;
  };
  return {
    controllers,
    books,
    receipts,
    restore() {
      ConnectionController.prototype.connect = connect;
      InputBook.prototype.admit = admit;
      InputBook.prototype.drain = drain;
    },
  };
}

const editorActive = {
  ready: true,
  old: 1,
  store: 0,
  empty: true,
  ended: 'document-replaced',
  final: 1,
  detached: true,
};
const editorDisposed = {
  released: 0,
  next: 1,
  replaced: true,
  oldWork: 0,
  pending: 1,
  before: '9',
  after: '7',
  revision: 1,
  final: 1,
};
const controllerActive = {
  phase: 'disposed',
  held: 1,
  left: 0,
  viewBefore: '1',
  viewAfter: null,
  acks: [1],
  releases: [1, 2],
  commands: 2,
  pending: 0,
  timers: 0,
  arms: [2000, 2000],
  peak: 1,
  disposed: 1,
  late: 1,
  dropped: 0,
};
const controllerDisposed = {
  phase: 'disposed',
  late: 3,
  view: null,
  sends: 0,
  timers: 0,
  settlements: 0,
  notifications: 0,
  disposed: 1,
  refused: 'disposed',
};
const inputsActive = {
  admitted: 8,
  refusal: 'queue-full',
  before: [8, 524288, 1],
  after: [0, 0, 0],
  cancelled: false,
  mark: true,
  kept: [1],
  disposed: [2, 3, 4, 5, 6, 7, 8, 9],
  unconfirmed: [1, 2, 3, 4, 5, 6, 7, 8, 9],
};
const inputsDisposed = {
  waiting: 0,
  bytes: 0,
  queued: 0,
  flight: false,
  kept: 0,
  repeat: 0,
  same: true,
  books: 2,
};

export async function adapterRun(adapter: UI, fault: Fault = 'none') {
  const live = installStoreSpy(fault === 'store');
  const seen = owners(fault);
  const out: Observation[] = [];
  try {
    await mount(adapter, async ({ editor, change, changes }) => {
      const store = editingOf(editor)?.target?.store;
      const old = live.live(store);
      const clock = new Clock(fault === 'timer');
      const sent: ClientMessage[] = [];
      const connected = connectEditor(editor, {
        transport: {
          send(m) {
            if (fault !== 'release' || m.kind !== 'release-view') sent.push(m);
          },
        },
        scheduler: clock,
        sizeOf: () => 65536,
      });
      if (!connected.ok) throw new Error('connection-refused');
      const conn = connected.connection;
      conn.receive(opened());
      const controller = seen.controllers[0]!;
      const watch = attachWatch(conn, adapter, fault === 'client');
      let final = 0;
      const off = conn.subscribe(() => {
        if (conn.state().ended) final++;
      });
      try {
        conn.setView('S', range(0));
        conn.receive(page(1, 0, '1'));
        conn.setView('S', range(1));
        conn.receive(page(1, 0, '9'));
        controller.pauseViews();
        conn.receive(page(2, 1, '2'));
        const held = controller.status().heldPages;
        const viewBefore = controller.view()?.cells[0]?.text;
        const ready = editor.enterValue('2', { row: 0, col: 0 }).ok;
        conn.receive({
          kind: 'refused',
          generation,
          requestId: 1,
          revision: 1,
          code: 'store-refused',
        });
        let admitted = 0;
        for (let i = 0; i < 8; i++)
          if (editor.enterValue(String(i + 3), { row: 0, col: i % 2 }).ok) admitted++;
        editor.enterValue('11', { row: 0, col: 0 });
        const refusal = conn.state().refusal;
        const cancelled = conn.cancel(2);
        const book = [...seen.books][0]!;
        const before = [book.waiting, book.bytes, book.kept.length];
        const stale = clock.callback();
        await change(undefined);
        const state = conn.state();
        const trace = controller.trace();
        const occurrences = (event: string) =>
          trace.records.filter((r) => r.event === event).length;
        out.push(
          observe('editor', adapter, 'active', editorActive, {
            ready,
            old,
            store: live.live(store),
            empty: editor.snapshot().status === 'empty' && editor.snapshot().sheets.length === 0,
            ended: state.ended,
            final,
            detached: !editingOf(editor)?.route,
          }),
          observe('controller', adapter, 'active', controllerActive, {
            phase: state.connection.phase,
            held,
            left: state.connection.heldPages,
            viewBefore,
            viewAfter: controller.view(),
            acks: sent.flatMap((m) => (m.kind === 'page-ack' ? [m.viewId] : [])),
            releases: sent.flatMap((m) => (m.kind === 'release-view' ? [m.viewId] : [])),
            commands: sent.filter((m) => m.kind === 'command').length,
            pending: state.connection.pending,
            timers: clock.pending.size,
            arms: [...clock.delays],
            peak: clock.peak,
            disposed: occurrences('dispose'),
            late: occurrences('late'),
            dropped: trace.dropped,
          }),
          observe('inputs', adapter, 'active', inputsActive, {
            admitted,
            refusal,
            before,
            after: [book.waiting, book.bytes, book.kept.length],
            cancelled,
            mark: seen.receipts.find((s) => s.inputId === 2)?.cancelRequested,
            kept: seen.receipts.filter((s) => s.outcome === 'kept').map((s) => s.inputId),
            disposed: seen.receipts.filter((s) => s.outcome === 'disposed').map((s) => s.inputId),
            unconfirmed: state.unconfirmed.map((s) => s.inputId),
          }),
          watch.active()
        );

        const n = sent.length;
        const settlements = seen.receipts.length;
        const unconfirmed = conn.state().unconfirmed;
        let notifications = 0;
        const stop = controller.subscribe(() => {
          notifications++;
        });
        editor.close();
        controller.dispose();
        book.dispose();
        const repeat = book.drain().length;
        await change(plainBook(9));
        const newStore = editingOf(editor)?.target?.store;
        const newClock = new Clock();
        const next = connectEditor(editor, { transport: { send() {} }, scheduler: newClock });
        if (!next.ok) throw new Error('replacement-refused');
        const other = next.connection;
        other.receive(opened(replacement));
        editor.enterValue('7', { row: 0, col: 0 });
        other.receive(receipt());
        const changesBefore = changes();
        stale();
        controller.resumeViews();
        controller.receive(page(2, 1, '9'));
        controller.receive(receipt());
        conn.receive(receipt());
        conn.channelUp();
        conn.channelDown();
        const refused = controller.calculate();
        const late = controller.trace().records;
        out.push(
          observe('controller', adapter, 'disposed', controllerDisposed, {
            phase: controller.status().phase,
            late: late.filter((t) => t.event === 'late').length,
            view: controller.view(),
            sends: sent.length - n,
            timers: clock.pending.size,
            settlements: seen.receipts.length - settlements,
            notifications,
            disposed: late.filter((t) => t.event === 'dispose').length,
            refused: refused.ok ? 'accepted' : refused.code,
          }),
          watch.disposed(),
          observe('inputs', adapter, 'disposed', inputsDisposed, {
            waiting: book.waiting,
            bytes: book.bytes,
            queued: book.queued.length,
            flight: !!book.inFlight,
            kept: book.kept.length,
            repeat,
            same:
              unconfirmed.length === conn.state().unconfirmed.length &&
              unconfirmed.every((u, i) => conn.state().unconfirmed[i] === u),
            books: seen.books.size,
          })
        );
        stop();
        const oldWork = changes() - changesBefore;
        const pending = other.state().pending.length;
        const initial = editor.snapshot().activeCell?.content;
        other.receive(receipt(replacement));
        out.push(
          observe('editor', adapter, 'disposed', editorDisposed, {
            released: live.live(store),
            next: live.live(newStore),
            replaced: !!store && !!newStore && store !== newStore,
            oldWork,
            pending,
            before: initial,
            after: editor.snapshot().activeCell?.content,
            revision: editor.snapshot().revision,
            final,
          })
        );
        out.push(
          observe(
            'client',
            adapter,
            'disposed',
            { removed: true, callbacks: 0 },
            watch.afterRelease(),
            'subscribe'
          )
        );
        other.disconnect();
      } finally {
        watch.close();
        off();
        conn.disconnect();
        clock.pending.clear();
      }
    });
  } finally {
    seen.restore();
    live.restore();
  }
  return out;
}

export async function inUnitDom<T>(run: () => Promise<T>): Promise<T> {
  const register = !GlobalRegistrator.isRegistered;
  if (register) GlobalRegistrator.register();
  try {
    return await run();
  } finally {
    if (register) {
      // A root can have queued its last notification during unmount.
      await turns(4);
      await GlobalRegistrator.unregister();
    }
  }
}

export function adapters() {
  return inUnitDom(async () => {
    const out = trials();
    for (const adapter of ['react', 'vue'] as const) {
      const base = await adapterRun(adapter);
      out.observations.push(...base);
      for (const busy of [false, true])
        for (const replay of [false, true]) {
          const variant = (busy ? 'busy' : 'receipt') + (replay ? '-late' : '-baseline');
          out.observations.push(
            observe(
              'controller',
              adapter,
              'disposed',
              reconnectExpected(busy),
              await reconnectRun(adapter, busy, replay),
              variant
            )
          );
        }
      const store = await adapterRun(adapter, 'store');
      const timer = await adapterRun(adapter, 'timer');
      const watch = await adapterRun(adapter, 'client');
      out.controls.push(
        detect(base, store, 'retain-store', 'editor', 'active', 'store'),
        detect(base, store, 'retain-old-store', 'editor', 'disposed', 'released'),
        detect(base, timer, 'retain-timer', 'controller', 'disposed', 'timers'),
        detect(
          base,
          await adapterRun(adapter, 'release'),
          'lost-release',
          'controller',
          'active',
          'releases'
        ),
        detect(
          base,
          await adapterRun(adapter, 'settlement'),
          'lost-settlement',
          'inputs',
          'active',
          'disposed'
        ),
        detect(base, watch, 'retain-watch', 'client', 'active', 'phase'),
        detect(base, watch, 'revived-watch', 'client', 'disposed', 'sends')
      );
    }
    return out;
  });
}

// Both receipt timers (the first send and a busy reply) retain the same in-flight input across
// channel replacement. Replaying a cancelled callback must leave only the current timer alive.
export async function reconnectRun(adapter: UI, busy: boolean, replay: boolean) {
  return mount(adapter, async ({ editor, change }) => {
    const clock = new Clock();
    const sent: ClientMessage[] = [];
    const result = connectEditor(editor, {
      transport: {
        send(m) {
          sent.push(m);
        },
      },
      scheduler: clock,
    });
    if (!result.ok) throw new Error('connection-refused');
    const conn = result.connection;
    try {
      conn.receive(opened());
      editor.enterValue('6', { row: 0, col: 0 });
      if (busy)
        conn.receive({ kind: 'refused', generation, requestId: 1, revision: 1, code: 'busy' });
      const old = clock.callback();
      conn.channelDown();
      const inactive = clock.pending.size;
      conn.channelUp();
      conn.receive(opened());
      const before = clock.pending.size;
      if (replay) old();
      const after = clock.pending.size;
      const commands = sent.filter((m) => m.kind === 'command');
      const pending = conn.state().connection.pending;
      await change(undefined);
      const left = clock.pending.size;
      const notes = sent.length;
      for (const callback of [...clock.pending.values()]) callback();
      return {
        inactive,
        before,
        after,
        commands: commands.length,
        same: commands.every((c) => c === commands[0]),
        pending,
        left,
        ended: conn.state().ended,
        extra: sent.length - notes,
        peak: clock.peak,
        waits: clock.delays,
      };
    } finally {
      conn.disconnect();
      clock.pending.clear();
    }
  });
}
export const reconnectExpected = (busy: boolean) => ({
  inactive: 0,
  before: 1,
  after: 1,
  commands: 2,
  same: true,
  pending: 1,
  left: 0,
  ended: 'document-replaced',
  extra: 0,
  peak: 1,
  waits: busy ? [2000, 2000, 4000] : [2000, 4000],
});

// Like the existing files owner, isolate the unit DOM and its framework module caches.
if (import.meta.main) {
  let line: string;
  try {
    line = JSON.stringify(await adapters());
  } catch {
    line = JSON.stringify({ error: 'adapter-failure' });
  }
  await new Promise<void>((resolve) => {
    process.stdout.write(line + '\n', () => resolve());
  });
  process.exit(0);
}
