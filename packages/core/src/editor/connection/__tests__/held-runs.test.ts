// Page credit across calculation runs (server design section 6). The host restarts a view for a
// newer run with a full credit. A paused reader then holds the pages of the newer run only: held
// pages of an older run leave the hold unacknowledged, and a late page takes no credit. Each
// acknowledgement names the run of its page.

import { describe, expect, test } from 'bun:test';
import { MAX_OUTSTANDING_PAGES } from '../views.ts';
import type { CalculationState, HostMessage } from '../types.ts';
import { cell, GEN, opened, page, setup } from './harness.ts';

const VIEW = { top: 0, left: 0, bottom: 9, right: 4 };

function paused() {
  const h = setup();
  h.c.setView('Items', VIEW);
  h.c.connect();
  h.c.receive(opened(5));
  h.c.pauseViews();
  return h;
}

const run = (runId: number, state: CalculationState = 'queued'): HostMessage => ({
  kind: 'calculation',
  generation: GEN,
  revision: 5,
  runId,
  state,
});

const acks = (h: ReturnType<typeof setup>) =>
  h.of('page-ack').map((m) => [m.viewId, m.runId, m.sequence]);

/** Four pages of view 1 at revision 5 for `runId`, the last one with `last`. */
function fourPages(h: ReturnType<typeof setup>, runId: number, last = false) {
  for (let s = 0; s < MAX_OUTSTANDING_PAGES; s += 1)
    h.c.receive(page(1, 5, runId, s, last && s === 3, [cell(s, runId, `r${runId}s${s}`)]));
}

describe('held pages across runs', () => {
  test('a newer run drops the held pages of the older run, without a flow violation', () => {
    const h = paused();
    fourPages(h, 0);
    expect(h.c.status().heldPages).toBe(4);
    h.c.receive(run(1));
    expect(h.c.status().heldPages).toBe(0);
    fourPages(h, 1);
    expect(h.c.status()).toMatchObject({ heldPages: 4, error: null, view: 'loading' });
    // No fresh view: the host restarted the same view.
    expect(h.of('view').length).toBe(1);
    expect(acks(h)).toEqual([]);
  });

  test('a page of a newer run replaces older held pages before its run message arrives', () => {
    const h = paused();
    fourPages(h, 0);
    h.c.receive(page(1, 5, 1, 0, false, [cell(0, 1, 'new')]));
    expect(h.c.status()).toMatchObject({ heldPages: 1, error: null });
  });

  test('a late page is not held and takes no credit', () => {
    const h = paused();
    h.c.receive(run(1));
    fourPages(h, 1);
    // Pages of run 0 that the host sent before the restart arrive after it.
    fourPages(h, 0);
    expect(h.c.status()).toMatchObject({ heldPages: 4, error: null });
    expect(h.of('view').length).toBe(1);
  });

  test('the control: one page past the credit of the same run is still a flow violation', () => {
    const h = paused();
    fourPages(h, 0);
    h.c.receive(page(1, 5, 0, 4, false));
    expect(h.c.status()).toMatchObject({ heldPages: 0, error: 'flow-violation' });
    expect(h.of('view').length).toBe(2);
  });

  test('on resume the held pages of the newer run publish, and each acknowledgement names it', () => {
    const h = paused();
    fourPages(h, 0);
    h.c.receive(run(1, 'unsupported'));
    fourPages(h, 1, true);
    h.c.resumeViews();
    expect(acks(h)).toEqual([
      [1, 1, 0],
      [1, 1, 1],
      [1, 1, 2],
      [1, 1, 3],
    ]);
    expect(h.c.view()).toMatchObject({ viewId: 1, runId: 1 });
    expect(h.c.view()?.cells.map((c) => c.text)).toEqual(['r1s0', 'r1s1', 'r1s2', 'r1s3']);
    expect(h.c.status()).toMatchObject({
      view: 'current',
      calculation: 'unsupported',
      heldPages: 0,
      error: null,
    });
  });

  test('a reader that does not pause acknowledges each page with its run', () => {
    const h = setup();
    h.c.setView('Items', VIEW);
    h.c.connect();
    h.c.receive(opened(5));
    h.c.receive(run(2));
    h.c.receive(page(1, 5, 2, 0, false));
    h.c.receive(page(1, 5, 2, 1, true));
    expect(acks(h)).toEqual([
      [1, 2, 0],
      [1, 2, 1],
    ]);
  });
});
