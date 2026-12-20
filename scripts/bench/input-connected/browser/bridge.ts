// Test build only. The driver owns the existing in-memory wire and its synthetic workbook.
import type { EditorConnection } from '../../../../packages/core/src/editor/connected-editor';
import type {
  ClientMessage,
  HostMessage,
} from '../../../../packages/core/src/editor/connection/types';

export type Port = typeof window & {
  workbook(): Promise<number[]>;
  dispatchWire(message: ClientMessage): Promise<void>;
  deliver(message: HostMessage): { notices: number; acks: number };
};
export function createLoopbackTransport() {
  const port = window as Port;
  let open = false,
    notices = 0,
    acks = 0;
  let unsubscribe: (() => void) | undefined;
  const stop = () => () => {};
  return {
    attach: async () => {},
    workbook: async () => new Uint8Array(await port.workbook()),
    subscribe: stop,
    subscribeWatches: stop,
    watchState: () => 'disabled',
    status: () => ({ state: open ? 'open' : 'attached' }),
    send(m: ClientMessage) {
      if (m.kind === 'page-ack') acks++;
      if (open) void port.dispatchWire(m);
    },
    async open(client: EditorConnection) {
      client.channelDown();
      unsubscribe = client.subscribe(() => notices++);
      port.deliver = (message) => {
        const before = notices,
          prior = acks;
        client.receive(message);
        return { notices: notices - before, acks: acks - prior };
      };
      open = true;
      client.channelUp();
    },
    close() {
      open = false;
      unsubscribe?.();
    },
  };
}
export function downloadSaved() {
  throw Error('unexpected save');
}
