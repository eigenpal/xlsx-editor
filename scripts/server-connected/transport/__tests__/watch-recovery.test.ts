import { expect, test } from 'bun:test';
import { ConnectionController } from '../../../../packages/core/src/editor/connection/controller';
import { createWatchClient } from '../../../../packages/core/src/editor/connection/watches';
import {
  HANDLE,
  AREA,
} from '../../../../packages/server/src/workbook-connection/__tests__/harness';
import { createLoopbackTransport } from '../browser-transport';
import { MAX_WATCH_QUEUE } from '../watch-lane';
import { AUTHORITY, flush, memoryHost } from './memory';

for (const burst of [4, MAX_WATCH_QUEUE / 2 + 1]) {
  test(`the watch client recovers after ${burst} fast add and remove pairs`, async () => {
    const m = memoryHost(undefined, { watches: { audit: () => 'allow' } });
    const t = createLoopbackTransport({
      base: 'http://' + AUTHORITY,
      fetch: m.fetch,
      timers: m.timers,
      watches: true,
      reopenAttempts: 2,
    });
    const wc = createWatchClient({
      session: HANDLE,
      transport: t,
      authorization: 'audit',
      credit: 1,
    });
    const editor = new ConnectionController({ transport: t, scheduler: m.timers });
    const target = { sheet: 'Items', range: { top: 1, left: 1, bottom: 1, right: 1 } };
    const first = wc.watch(target);
    t.subscribeWatches((msg) => wc.receive(msg));
    t.subscribe(() => {
      if (t.watchState() !== 'open') wc.channelDown();
    });
    try {
      await t.attach();
      editor.setView('Items', AREA);
      editor.connect();
      await t.open(editor);
      await flush(800);
      expect(wc.status().phase).toBe('ready');
      const channel = wc.status().channel;
      for (let i = 0; i < burst; i++) {
        const added = wc.watch(target);
        if (!added.ok) throw Error(added.code);
        wc.remove(added.key);
      }
      await flush(3000);
      m.timers.advance(250);
      await flush(800);
      expect(t.watchState()).toBe('open');
      expect(wc.status()).toMatchObject({
        phase: 'ready',
        channel: channel + (burst * 2 > MAX_WATCH_QUEUE ? 1 : 0),
      });
      expect(editor.status().phase).toBe('online');
      if (!first.ok) throw Error(first.code);
      expect(wc.read(first.key)?.state).toBe('current');
    } finally {
      editor.dispose();
      wc.dispose();
      await t.close();
      await m.host.close();
      await flush();
      expect(m.timers.pending).toBe(0);
    }
  });
}
