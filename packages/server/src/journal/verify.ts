/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Replay verification before an irreversible change of the replay base (design section 2,
// "Durable edits", and section 6, "Storage"). The journal cannot tell from its frames whether a
// checkpoint with the commands after it replays to the current state: an undo after the checkpoint
// can need a history entry that only the old base holds, even when the oldest retained entry is
// newer. So the owner's verifier replays the candidate, and the source stays authoritative until it
// answers `true`. The journal never reads the bytes it streams: it only gives each replay once, in
// bounded pieces, and stops it when the verifier answers.
import type { CheckpointState, ReplayCandidate, ReplayItem, ReplayPlan } from './types.ts';

/** A replay plan before it is guarded: `replay` reads the region again on each call. */
export interface PlanSource {
  readonly origin: ReplayPlan['origin'];
  readonly base: CheckpointState;
  readonly commands: number;
  readonly bytes: number;
  readonly replay: () => AsyncIterable<ReplayItem>;
}

const CLOSED: ReplayItem = Object.freeze({ kind: 'failed', reason: 'closed' });

/**
 * Runs `verify` on the two plans. True only when it answers the value `true`. A missing verifier,
 * any other answer, a rejection or a throw is false. Each replay runs once and ends at the answer.
 */
export async function verifyReplay(
  verify: unknown,
  purpose: ReplayCandidate['purpose'],
  revision: number,
  sequence: number,
  source: PlanSource,
  candidate: PlanSource
): Promise<boolean> {
  if (typeof verify !== 'function') return false;
  let live = true;
  const open = () => live;
  const subject: ReplayCandidate = Object.freeze({
    purpose,
    revision,
    sequence,
    source: guard(source, open),
    candidate: guard(candidate, open),
  });
  try {
    return (await verify(subject)) === true;
  } catch {
    return false;
  } finally {
    live = false;
  }
}

function guard(p: PlanSource, open: () => boolean): ReplayPlan {
  let used = false;
  return Object.freeze({
    origin: p.origin,
    base: Object.freeze({ ...p.base }),
    commands: p.commands,
    bytes: p.bytes,
    replay: (): AsyncIterable<ReplayItem> => {
      const first = !used;
      used = true;
      return guarded(first ? p.replay : null, open);
    },
  });
}

async function* guarded(
  make: (() => AsyncIterable<ReplayItem>) | null,
  open: () => boolean
): AsyncGenerator<ReplayItem> {
  if (make === null || !open()) {
    yield CLOSED;
    return;
  }
  for await (const item of make()) {
    if (!open()) {
      yield CLOSED;
      return;
    }
    yield item;
    if (item.kind === 'failed') return;
  }
}
