import { expect, test } from 'bun:test';
import { MAX_SENDS, RECEIPT_WAIT_MS } from '../controller';
import { setup, GEN, edit, page, cell, opened, receipt } from './harness';

function session() {
  const h = setup();
  h.c.setView('Items', { top: 0, bottom: 3, left: 0, right: 3 });
  h.c.connect();
  h.c.receive(opened(1));
  return h;
}

for (const code of ['request-gap', 'stale-generation'] as const) {
  for (const replace of [false, true]) {
    test(
      code + ' retains the retry count across ' + (replace ? 'channel changes' : 'timeouts'),
      () => {
        const h = session();
        h.c.submit(edit('B2', 4));
        for (let i = 0; i < 10; i++) {
          if (!replace) h.scheduler.advance(RECEIPT_WAIT_MS * 8);
          h.c.receive({ kind: 'refused', generation: GEN, requestId: 1, revision: 1, code });
          if (replace) {
            h.c.channelDown();
            h.c.channelUp();
          }
          h.c.receive(opened(1));
        }
        expect(h.of('command')).toHaveLength(MAX_SENDS);
        expect(h.c.status()).toMatchObject({ phase: 'failed', pending: 1 });
        expect(h.scheduler.timers.size).toBe(0);
        h.c.resync();
        h.c.receive(opened(1));
        expect(h.of('command')).toHaveLength(MAX_SENDS + 1);
        expect(h.of('command').at(-1)).toEqual(h.of('command')[0]);
        h.c.receive(receipt(1, 1));
        expect(h.c.status()).toMatchObject({ phase: 'online', pending: 0, revision: 2 });
        h.c.dispose();
      }
    );
  }
}

for (const paused of [false, true]) {
  test(
    'revocation drops late replies and clears ' + (paused ? 'held' : 'published') + ' pages',
    () => {
      const h = session();
      const update = page(1, 1, 1, 0, true, [cell(3, 3, '31')]);
      if (paused) h.c.pauseViews();
      h.c.receive(update);
      if (paused) expect(h.c.status().heldPages).toBe(1);
      else expect(h.c.view()).not.toBeNull();
      h.c.submit(edit('B2', 4));
      h.c.receive({ kind: 'denied', code: 'revoked' });
      const before = h.sent.length;
      expect(h.c.view()).toBeNull();
      expect(h.c.status()).toMatchObject({
        phase: 'unauthorized',
        view: 'none',
        heldPages: 0,
        pending: 1,
      });
      h.c.resumeViews();
      let notices = 0;
      h.c.subscribe(() => notices++);
      h.c.receive(update);
      h.c.receive({
        kind: 'refused',
        generation: GEN,
        requestId: 1,
        revision: 1,
        code: 'request-gap',
      });
      h.c.receive(opened(1));
      h.c.receive(receipt(1, 1));
      expect(h.c.status()).toMatchObject({
        phase: 'unauthorized',
        view: 'none',
        revision: 1,
        pending: 1,
        error: 'revoked',
      });
      expect(h.sent).toHaveLength(before);
      expect(h.views).toHaveLength(paused ? 0 : 1);
      expect(notices).toBe(0);
      h.c.dispose();
    }
  );
}
