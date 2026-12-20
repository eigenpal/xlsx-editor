// Executed checks of `ReceiptWindow.close` (server task 2.3; design 2.2: the receipt before the
// base revision). Each check calls the real `ReceiptWindow` of
// `packages/server/src/workbook-command/window.ts` with commands that the real `decodeCommand`
// makes from fixed synthetic bytes. Nothing here starts a worker, a timer or a file.
//
// The session closes its window after an unknown journal outcome. After `close`, the ticket in
// flight is gone, every preflight is `closed`, and replay faults. The session then rebuilds a new
// window from durable state (`snapshot`, `restore`), which keeps the receipts and the revision:
// a retry of a committed id is a duplicate, and a stale base revision is still refused.
//
// States of the route: `active` closes a window with a ticket in flight or after a commit;
// `disposed` closes a window that is already closed. The controls run the same window without
// a close: a released id stays free, and the generation and the revision guards refuse first.
import { createHash } from 'node:crypto';
import { decodeCommand } from '../../../../packages/server/src/workbook-command/decode.ts';
import type {
  CommandEnvelope,
  CommandRecord,
  ContentDigest,
} from '../../../../packages/server/src/workbook-command/types.ts';
import {
  ReceiptWindow,
  type Preflight,
} from '../../../../packages/server/src/workbook-command/window.ts';
import { code, runCase, type Observation } from '../supervisor/observe.ts';
import { loadedIdentity } from './harness.ts';
import { RECEIPT_CLOSE } from './subjects.ts';

/** The harness identity of this family, taken when the module loads: the code that runs. */
export const WINDOW_IDENTITY = loadedIdentity('window');

/** The fixed generation of every window: 32 lowercase hexadecimal digits. */
export const GENERATION = '00112233445566778899aabbccddeeff';
const OTHER = 'ffeeddccbbaa99887766554433221100';

const enc = new TextEncoder();

/** One decoded command and its content digest, from fixed synthetic bytes. */
export function command(requestId: number, baseRevision: number, value: number, gen = GENERATION) {
  const bytes = enc.encode(
    JSON.stringify({
      protocol: 1,
      generation: gen,
      requestId,
      baseRevision,
      kind: 'edit',
      ops: [{ op: 'setCellValue', sheet: 'S', ref: 'A1', value: { type: 'number', value } }],
    })
  );
  const decoded = decodeCommand(bytes);
  if (!decoded.ok) throw new Error('synthetic command refused');
  const envelope: CommandEnvelope = decoded.envelope;
  const digest = createHash('sha256').update(envelope.canonical).digest('hex') as ContentDigest;
  return { envelope, digest };
}

const kind = (p: Preflight): string => (p.ok ? p.kind : p.code);

/** How a check closes a window. A fault control substitutes a step that skips the close. */
export type CloseStep = (window: ReceiptWindow) => void;
export const realClose: CloseStep = (window) => window.close();

function newTicket(w: ReceiptWindow, requestId: number, base: number, value: number) {
  const c = command(requestId, base, value);
  const p = w.preflight(c.envelope, c.digest);
  if (!p.ok || p.kind !== 'new') throw new Error('no ticket');
  return p.ticket;
}

/** A record for `replay`: only its receipt is read. */
const recordOf = (receipt: CommandRecord['receipt']) => ({ receipt }) as unknown as CommandRecord;

/** A ticket in flight, then close: the ticket is gone, the retry is `closed`, replay faults. */
async function ticketDropped(close: CloseStep): Promise<string> {
  const w = ReceiptWindow.open(GENERATION as never);
  const ticket = newTicket(w, 1, 1, 5);
  close(w);
  const c = command(1, 1, 5);
  const again = kind(w.preflight(c.envelope, c.digest));
  let commit = 'done';
  try {
    w.commit(ticket, w.receiptFor(ticket, true));
  } catch {
    commit = 'refused';
  }
  const replayed = w.replay(
    recordOf({
      requestId: 1,
      kind: 'edit',
      baseRevision: 1,
      revision: 2,
      outcome: 'accepted',
      contentDigest: c.digest,
    } as CommandRecord['receipt'])
  );
  return code([
    ['closed', w.closed ? 'yes' : 'no'],
    ['again', again],
    ['commit', commit],
    ['replay', replayed.ok ? 'ok' : replayed.fault],
    ['rev', w.revision],
  ]);
}

/**
 * A committed command, then close: the retry is `closed`. A window restored from the snapshot
 * keeps the receipt and the revision: the retry is a duplicate, a stale base is refused, and the
 * next id at the new revision gets a ticket.
 */
async function afterCommit(close: CloseStep): Promise<string> {
  const w = ReceiptWindow.open(GENERATION as never);
  const ticket = newTicket(w, 1, 1, 5);
  w.commit(ticket, w.receiptFor(ticket, true));
  close(w);
  const retry = command(1, 1, 5);
  const closedRetry = kind(w.preflight(retry.envelope, retry.digest));
  const restored = ReceiptWindow.restore(GENERATION as never, w.snapshot());
  if (!restored.ok) return code([['restore', restored.fault]]);
  const r = restored.window;
  const dup = kind(r.preflight(retry.envelope, retry.digest));
  const stale = command(2, 1, 6);
  const staleKind = kind(r.preflight(stale.envelope, stale.digest));
  const next = command(2, 2, 6);
  const nextKind = kind(r.preflight(next.envelope, next.digest));
  return code([
    ['rev', w.revision],
    ['retry', closedRetry],
    ['restored', dup],
    ['stale', staleKind === 'stale-revision' ? 'refused' : staleKind],
    ['next', nextKind],
  ]);
}

/** Close twice: the second close changes nothing, and the window still refuses and faults. */
async function closeTwice(close: CloseStep): Promise<string> {
  const w = ReceiptWindow.open(GENERATION as never);
  close(w);
  close(w);
  const c = command(1, 1, 5);
  const p = kind(w.preflight(c.envelope, c.digest));
  const n = w.counters();
  const replayed = w.replay(
    recordOf({
      requestId: 1,
      kind: 'edit',
      baseRevision: 1,
      revision: 2,
      outcome: 'accepted',
      contentDigest: c.digest,
    } as CommandRecord['receipt'])
  );
  return code([
    ['closed', w.closed ? 'yes' : 'no'],
    ['preflight', p],
    ['refused', n.refused.closed],
    ['tickets', n.tickets],
    ['replay', replayed.ok ? 'ok' : replayed.fault],
  ]);
}

/** Control without a close: a released id stays free, and a stale base is refused. */
async function releasedOpen(): Promise<string> {
  const w = ReceiptWindow.open(GENERATION as never);
  const first = newTicket(w, 1, 1, 5);
  const busy = command(1, 1, 5);
  const busyKind = kind(w.preflight(busy.envelope, busy.digest));
  w.release(first);
  const again = kind(w.preflight(busy.envelope, busy.digest));
  return code([
    ['closed', w.closed ? 'yes' : 'no'],
    ['busy', busyKind],
    ['again', again],
    ['rev', w.revision],
  ]);
}

/** Control without a close: another generation and a stale base revision are refused. */
async function guarded(): Promise<string> {
  const w = ReceiptWindow.open(GENERATION as never);
  const other = command(1, 1, 5, OTHER);
  const gen = kind(w.preflight(other.envelope, other.digest));
  const stale = command(1, 2, 5);
  const rev = kind(w.preflight(stale.envelope, stale.digest));
  const n = w.counters();
  return code([
    ['closed', w.closed ? 'yes' : 'no'],
    ['gen', gen],
    ['base', rev],
    ['tickets', n.tickets],
  ]);
}

export interface WindowCase {
  readonly check: string;
  readonly state: 'active' | 'disposed';
  readonly role: Observation['role'];
  readonly expected: string;
  readonly body: (close: CloseStep) => Promise<string>;
}

const W = 'workbook-write.receipt-window.close';

export const WINDOW_CASES: readonly WindowCase[] = [
  {
    check: `${W}.active.ticket-dropped`,
    state: 'active',
    role: 'positive',
    expected: 'closed-yes.again-closed.commit-refused.replay-closed.rev-1',
    body: ticketDropped,
  },
  {
    check: `${W}.active.after-commit`,
    state: 'active',
    role: 'positive',
    expected: 'rev-2.retry-closed.restored-duplicate.stale-refused.next-new',
    body: afterCommit,
  },
  {
    check: `${W}.disposed.twice`,
    state: 'disposed',
    role: 'positive',
    expected: 'closed-yes.preflight-closed.refused-1.tickets-0.replay-closed',
    body: closeTwice,
  },
  {
    check: `${W}.active.released-open`,
    state: 'active',
    role: 'control',
    expected: 'closed-no.busy-busy.again-new.rev-1',
    body: () => releasedOpen(),
  },
  {
    check: `${W}.active.guarded`,
    state: 'active',
    role: 'control',
    expected: 'closed-no.gen-stale-generation.base-stale-revision.tickets-0',
    body: () => guarded(),
  },
];

/** Runs the window checks. A fault control passes another close step or a subset of the cases. */
export async function windowChecks(
  close: CloseStep = realClose,
  cases: readonly WindowCase[] = WINDOW_CASES
): Promise<Observation[]> {
  const out: Observation[] = [];
  for (const k of cases)
    out.push(
      await runCase({
        id: RECEIPT_CLOSE,
        check: k.check,
        adapter: 'core',
        state: k.state,
        role: k.role,
        input: { harness: 'receipt-window', source: WINDOW_IDENTITY.digest, check: k.check },
        expected: k.expected,
        run: () => k.body(close),
      })
    );
  return out;
}
