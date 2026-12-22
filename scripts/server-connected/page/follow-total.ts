// The page follows one cell outside the viewport. The watch has no edit rights.
// Never use a previous stored x:v (ECMA-376 Part 1, 18.3.1.96, ST_Xstring)
// to fill in a current calculation's missing answer.
import {
  createWatchClient,
  type WatchClient,
} from '../../../packages/core/src/editor/connection/watches';
import type { ConnectedCellResults } from '../../../packages/core/src/editor/connected-editor';
import type { LoopbackTransport } from '../transport/browser-transport';
import { settledTotal, totalText, type showTotal } from './result';

type Answer = ReturnType<typeof showTotal>;
type Transport = Pick<LoopbackTransport, 'subscribeWatches' | 'watch' | 'watchState'>;

export function followTotal(transport: Transport, notify: () => void) {
  let client: WatchClient | undefined;
  let key: number | undefined;
  // The channels open independently. Before the editor confirms its session
  // only the greeting (or a terminal answer) can arrive. Keep one slot.
  let greeting: unknown;
  const stop = transport.subscribeWatches((message) => {
    if (!client) greeting = message;
    else {
      client.receive(message);
      notify();
    }
  });

  function answer(
    generation: string | null,
    results: ConnectedCellResults | null,
    visible: Answer
  ): Answer {
    if (transport.watchState() !== 'open') {
      greeting = undefined;
      client?.channelDown();
      return visible;
    }
    if (!generation) return visible;
    if (!client) {
      client = createWatchClient({
        authorization: 'audit',
        session: { generation },
        transport,
        credit: 1,
      });
      const added = client.watch({
        sheet: 'Items',
        range: { top: 3, left: 3, bottom: 3, right: 3 },
      });
      if (added.ok) key = added.key;
      if (greeting !== undefined) client.receive(greeting);
      greeting = undefined;
    }
    if (
      !client.observeSession(generation) ||
      key === undefined ||
      visible.tag !== 'Outside view' ||
      !results ||
      results.sheet !== 'Items'
    )
      return visible;
    const snapshot = client.read(key);
    if (
      snapshot?.state !== 'current' ||
      snapshot.revision !== results.revision ||
      snapshot.runId !== results.runId
    )
      return visible;
    const value = client.cell(key, 3, 3);
    if (value.kind === 'missing' || value.fresh !== 'current') return visible;
    const cell = value.kind === 'cell' ? value.cell : undefined;
    if (results.state === 'stored' && cell?.state === 'stored')
      return { tag: 'Stored', text: totalText(results, cell), incomplete: false };
    if (!results.current) return visible;
    return settledTotal(results, cell, 'watch');
  }

  return {
    answer,
    dispose() {
      stop();
      greeting = undefined;
      client?.dispose();
    },
  };
}
