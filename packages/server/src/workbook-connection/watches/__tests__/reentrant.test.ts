/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/

import { expect, test } from 'bun:test';
import { A1_C3, ackAll, delivered, num, pages, setup, watch } from './watch-harness';

test('a repeated result follows the editor run, also after a failed calculation', async () => {
  const s = setup();
  s.hub.receive(watch(1, A1_C3));
  await ackAll(s);
  s.facade.generation = 1;
  s.facade.writerToken = 7;
  s.facade.sheets.set(0, [{ ...num(0, 0, 41), formula: true, origin: 'proven' }]);
  for (const runId of [1, 2, 4, 4, 2]) {
    s.hub.result({ revision: 1, generation: 1, writerToken: 7, runId });
    await ackAll(s);
    expect(delivered(s.sent, 1)).toEqual(['0,0=41/current']);
  }
  expect(pages(s.sent, 1).map((p) => p.runId)).toEqual([0, 1, 2, 4]);
  s.hub.dispose();
});

for (const stage of ['request', 'read', 'delivery'] as const) {
  test(`replacing the channel in the ${stage} callback abandons the old subscription`, async () => {
    const s = setup();
    s.audit = (check) => {
      if (check.stage === stage) {
        s.audit = 'allow';
        s.hub.channelUp();
      }
      return 'allow';
    };
    s.hub.receive(watch(1, A1_C3));
    await s.hub.settled();
    expect(s.facade.queries).toHaveLength(stage === 'delivery' ? 1 : 0);
    expect(s.sent).toMatchObject([{ kind: 'watch-ready', channel: 2 }]);
    s.hub.receive(watch(1, A1_C3));
    await ackAll(s);
    expect(pages(s.sent, 1)).toMatchObject([{ channel: 2, version: 1 }]);
    s.hub.dispose();
  });
}

for (const action of ['remove', 'reopen']) {
  test(`a stale notice can ${action} another subscription before its turn`, async () => {
    const s = setup({
      send(m) {
        if (m.kind !== 'watch-stale' || m.watchId !== 1) return;
        if (action === 'remove') s.hub.receive({ kind: 'unwatch', watchId: 2 });
        else s.hub.channelUp();
      },
    });
    s.hub.receive(watch(1, A1_C3));
    s.hub.receive(watch(2, A1_C3));
    await ackAll(s);
    expect(pages(s.sent)).toHaveLength(2);
    s.sent.length = 0;
    s.facade.revision = 2;
    s.hub.invalidate(2, { scope: 'workbook' });
    await ackAll(s);
    expect(s.sent.filter((m) => m.kind === 'watch-stale')).toMatchObject([
      { channel: 1, watchId: 1 },
    ]);
    expect(pages(s.sent, 2)).toHaveLength(0);
    s.hub.dispose();
  });
}
