// The audit client is opt-in. The host of a mounted editor binds it to the generation it saw
// in the opening message and releases it on the final connection notification.
import type { EditorConnection } from '../../../../packages/core/src/editor/connected-editor.ts';
import {
  createWatchClient,
  type WatchClientMessage,
  type WatchPageMessage,
} from '../../../../packages/core/src/editor/connection/watches/index.ts';
import { observe, range, type UI } from './common.ts';

const ready = (channel: number) => ({
  kind: 'watch-ready',
  channel,
  maxWatches: 1,
  maxWatchCells: 1,
  maxTotalCells: 1,
  maxCredit: 1,
});
const page = (watchId: number, col: number, text: string): WatchPageMessage => ({
  kind: 'watch-page',
  channel: 1,
  watchId,
  version: 1,
  revision: 1,
  runId: 1,
  sequence: 0,
  last: true,
  bytes: 57,
  cells: [{ row: 0, col, state: 'current', valueKind: 'number', text }],
});
const active = {
  key: 1,
  replaced: true,
  held: '1',
  missing: 'missing',
  newValue: '2',
  obsolete: 'missing',
  late: 1,
  pages: 2,
  acks: 2,
  sends: ['watch', 'watch-ack', 'watch', 'watch-ack'],
  slots: 1,
  refused: 'too-many',
  phase: 'disposed',
  values: 0,
  state: 'ended',
  final: 1,
};
const disposed = {
  phase: 'disposed',
  remaining: 'missing',
  calls: 0,
  sends: 0,
  late: 3,
  pages: 2,
  acks: 2,
  rejected: 'disposed',
  resyncs: 0,
  staleSession: false,
};

export function attachWatch(connection: EditorConnection, adapter: UI, skip: boolean) {
  const generation = connection.state().connection.generation;
  if (!generation) throw new Error('missing-generation');
  const sent: WatchClientMessage[] = [];
  const client = createWatchClient({
    session: { generation },
    authorization: 'audit',
    transport: {
      watch(m) {
        sent.push(m);
        return true;
      },
    },
  });
  let calls = 0;
  let final = 0;
  const off = client.subscribe(() => {
    calls++;
    if (client.status().phase === 'disposed') final++;
  });
  const stop = connection.subscribe(() => {
    if (connection.state().ended && !skip) client.dispose();
  });
  const target = (col: number) => ({ sheet: 'S', range: range(col) });
  const value = (col: number) => {
    const seen = client.cell(1, 0, col);
    return seen.kind === 'cell' ? seen.cell.text : seen.kind;
  };
  client.receive(ready(1));
  const first = client.watch(target(0));
  client.receive(page(1, 0, '1'));
  const excess = client.watch(target(1));
  const replaced = client.replace(1, target(1));
  const held = value(0);
  client.receive({ kind: 'watch-removed', channel: 1, watchId: 1 });
  const missing = value(1);
  client.receive(page(2, 1, '2'));
  client.receive(page(1, 0, '9'));
  const newValue = value(1);
  const obsolete = value(0);
  return {
    active() {
      const c = client.counters();
      return observe('client', adapter, 'active', active, {
        key: first.ok ? first.key : 0,
        replaced: replaced.ok,
        held,
        missing,
        newValue,
        obsolete,
        late: c.late,
        pages: c.pages,
        acks: c.acks,
        sends: sent.map((m) => m.kind),
        slots: client.list().length,
        refused: excess.ok ? 'accepted' : excess.code,
        phase: client.status().phase,
        values: client.read(1)?.cells,
        state: client.read(1)?.state,
        final,
      });
    },
    disposed() {
      const count = calls;
      const n = sent.length;
      if (!skip) client.dispose();
      client.receive(ready(2));
      client.receive(page(2, 1, '9'));
      const rejected = client.watch(target(0));
      const staleSession = client.observeSession('another');
      const c = client.counters();
      return observe('client', adapter, 'disposed', disposed, {
        phase: client.status().phase,
        remaining: value(1),
        calls: calls - count,
        sends: sent.length - n,
        late: c.late,
        pages: c.pages,
        acks: c.acks,
        rejected: rejected.ok ? 'accepted' : rejected.code,
        resyncs: c.resyncs,
        staleSession,
      });
    },
    afterRelease() {
      let callbacks = 0;
      const unsubscribe = client.subscribe(() => {
        callbacks++;
      });
      const removed = client.remove(1);
      unsubscribe();
      return { removed, callbacks };
    },
    close() {
      stop();
      off();
      client.dispose();
    },
  };
}
