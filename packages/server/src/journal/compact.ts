/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Compaction transfer (design section 6, "Storage"). It copies the `open` frame, the base
// checkpoint and every frame after the base into an EMPTY region, byte for byte, so sequences,
// writer tokens and receipt snapshots stay the same. It syncs, then verifies the copy with a full
// reopen scan and compares the state. Then the owner's verifier replays the copy beside the source:
// a scan checks frames and digests, not that the base with its commands opens. Only a copy that
// both checks verify retires the source. A failure leaves the source open and unchanged and
// rewinds the target to empty.
//
// Every wait (a read, an append, the scan, the verifier) lets another writer act: the owner can
// revoke the source lease and a new owner can append to the source region, or the target can lose
// its claim or change. So after the last wait, in one synchronous step, the source and the copy
// are checked again and the source journal closes. No retirement follows a wait.
import { sameBytes } from './frame.ts';
import { Journal, openJournal } from './journal.ts';
import type { JournalRegion } from './region.ts';
import type { DurableJournal, JournalOpenRefusal, JournalResult, ReplayVerifier } from './types.ts';
import { verifyReplay } from './verify.ts';

export async function compactJournal(
  source: DurableJournal,
  target: JournalRegion,
  verify: ReplayVerifier
): Promise<JournalResult> {
  if (!(source instanceof Journal)) return { ok: false, reason: 'invalid' };
  if (typeof verify !== 'function') return { ok: false, reason: 'invalid' };
  const before = source.state;
  const plan = source.lockForCopy();
  if (plan === null) return { ok: false, reason: source.state.closed ? 'closed' : 'busy' };
  let verified = false;
  try {
    const copied = plan.openEnd + (plan.size - plan.baseOffset);
    if (target.size !== 0) return { ok: false, reason: 'not-empty' };
    if (copied + plan.limits.reserveBytes > target.capacity)
      return { ok: false, reason: 'capacity' };
    let written = 0;
    const fail = async (reason: JournalOpenRefusal): Promise<JournalResult> => {
      await target.rewind(0);
      return { ok: false, reason };
    };
    for (const [from, to] of [
      [0, plan.openEnd],
      [plan.baseOffset, plan.size],
    ] as const) {
      for (let at = from; at < to;) {
        const n = Math.min(plan.limits.chunkBytes, to - at);
        const bytes = await plan.region.read(at, n);
        if (bytes === null || bytes.byteLength !== n) return fail('read');
        const r = await target.append(bytes);
        if (!r.ok || r.offset !== written) return fail('store');
        written += n;
        at += n;
      }
    }
    if (target.size !== copied || !(await target.sync())) return fail('store');
    const reopened = await openJournal(target, plan.limits);
    if (!reopened.ok) return fail('verify');
    if (!sameState(before, reopened.journal, source)) return fail('verify');
    const copy = reopened.journal as Journal;
    const replayed = await verifyReplay(
      verify,
      'compact',
      before.revision,
      before.sequence,
      source.basePlan(),
      copy.basePlan()
    );
    if (!replayed) return fail('verify');
    // The last synchronous step: no wait from these checks to the retirement in `finally`.
    if (!source.copyIntact(plan)) return fail('closed');
    if (!copy.intact()) return fail('verify');
    verified = true;
    return reopened;
  } finally {
    source.unlockCopy(verified);
  }
}

function sameState(before: Journal['state'], copy: DurableJournal, source: Journal): boolean {
  const after = copy.state;
  if (after.revision !== before.revision || after.sequence !== before.sequence) return false;
  if (after.writerToken !== before.writerToken || after.receipts !== before.receipts) return false;
  if (JSON.stringify(after.base) !== JSON.stringify(before.base)) return false;
  if (JSON.stringify(after.pending) !== JSON.stringify(before.pending)) return false;
  if (!(copy instanceof Journal) || !sameBytes(copy.generation(), source.generation()))
    return false;
  const a = copy.receiptsForCheck();
  const b = source.receiptsForCheck();
  const ea = new Uint8Array(a.encodedBytes());
  const eb = new Uint8Array(b.encodedBytes());
  a.encode(ea, 0);
  b.encode(eb, 0);
  return sameBytes(ea, eb);
}
