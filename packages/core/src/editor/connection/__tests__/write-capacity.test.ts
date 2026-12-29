// The writer refuses a command whose record has no room (`write-capacity`). The refusal is
// definite: the client keeps the input, sends the same request no more, and stays online. A lost
// reply stays unknown: the client repeats the identical request and never calls it refused.
import { expect, test } from 'bun:test';
import { MAX_SENDS, RECEIPT_WAIT_MS } from '../controller.ts';
import type { HostMessage } from '../types.ts';
import { edit, GEN, opened, receipt, setup } from './harness.ts';

const refused: HostMessage = {
  kind: 'refused',
  generation: GEN,
  requestId: 1,
  code: 'write-capacity',
  revision: 1,
};

function online() {
  const h = setup();
  h.c.connect();
  h.c.receive(opened(1));
  return h;
}

test('a capacity refusal keeps the input, stays online and frees the request id', () => {
  const h = online();
  h.c.submit(edit('A30', 46378));
  h.c.receive(refused);
  h.scheduler.advance(RECEIPT_WAIT_MS * 64);
  expect(h.of('command')).toHaveLength(1);
  expect(h.c.status()).toMatchObject({ phase: 'online', revision: 1, pending: 0 });
  expect(h.c.unconfirmed()).toMatchObject([
    { command: edit('A30', 46378), reason: 'write-capacity' },
  ]);
  h.c.submit(edit('A30', 1));
  expect(h.lastCommand()).toMatchObject({ requestId: 1, baseRevision: 1, command: edit('A30', 1) });
  h.c.receive(receipt(1, 1));
  expect(h.c.status()).toMatchObject({ phase: 'online', revision: 2, pending: 0 });
  expect(h.c.unconfirmed()).toHaveLength(1);
});

test('a refusal after a repeated send settles once, and a hello comes before the next input', () => {
  const h = online();
  h.c.submit(edit('A30', 46378));
  h.scheduler.advance(RECEIPT_WAIT_MS);
  expect(h.of('command')).toHaveLength(2);
  h.c.receive(refused);
  expect(h.c.status().phase).toBe('connecting');
  h.c.submit(edit('A30', 1));
  // The reply to the second copy never settles the next input.
  h.c.receive(refused);
  expect(h.of('command')).toHaveLength(2);
  h.c.receive(opened(1));
  expect(h.lastCommand().command).toEqual(edit('A30', 1));
  expect(h.c.pending()).toHaveLength(1);
  expect(h.settled.map((s) => [s.outcome, s.reason])).toEqual([['kept', 'write-capacity']]);
});

test('the control: without a reply the outcome stays unknown until the writer answers', () => {
  const h = online();
  h.c.submit(edit('A30', 46378));
  h.scheduler.advance(RECEIPT_WAIT_MS * 2 ** MAX_SENDS);
  expect(h.of('command')).toHaveLength(MAX_SENDS);
  expect(h.c.status()).toMatchObject({ phase: 'failed', error: 'retry-exhausted', pending: 1 });
  expect(h.c.unconfirmed()).toEqual([]);
  h.c.resync();
  expect(h.c.status()).toMatchObject({ phase: 'connecting', pending: 1 });
  // The first write ended while the client waited: the late refusal still settles the input.
  h.c.receive(refused);
  h.c.receive(opened(1));
  expect(h.c.status()).toMatchObject({ phase: 'online', pending: 0 });
  expect(h.c.unconfirmed()).toMatchObject([{ reason: 'write-capacity' }]);
});
