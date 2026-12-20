// The save copies of the writer save cases (server-workbook-calculation task 2.4; design section
// 5, "Save and recovery"). Development-only. The supervisor side never opens a copy: it reads the
// chunks that the production facade lends (`access.save`), counts and hashes them, and compares
// them with the header of the copy and with independent rules. A reopen in a second session is
// the only reader of the copy content, on a worker.
//
// The rules of the expected header come from the save contract, not from a run:
// - A save of a session with no edit since its open, or of an unchanged revision, writes no
//   cache: the copy is the committed package as it is (`caches: 'none'`), with the flags of the
//   package (`incomplete: null`), and nothing written, unresolved, listed or uncached.
// - A stale save after an edit keeps every prior cache (`x:v`, `s:ST_Xstring`, ECMA-376 Part 1,
//   18.3.1.96) and records incomplete calculation: it sets `fullCalcOnLoad` of `x:calcPr`
//   (`CT_CalcPr`, 18.2.2), so `incomplete` is true. No case asks for an evaluation, so the
//   session holds no verified value: nothing is written as a previous value, the plan of kept
//   caches does not count unresolved cells (null), and nothing is listed or uncached.
// - The length and the SHA-256 digest of the delivered bytes equal those of the header, the copy
//   comes in one chunk (its bound, `SAVE_MAX_OUTPUT_BYTES`, is one chunk), and the delivery ends
//   with no refusal.
import { createHash } from 'node:crypto';
import type { DocumentOperation } from '../../packages/server/src/authority/types';
import type { SaveAccessResult } from '../../packages/server/src/workbook-access/copy-types';
import { type OutcomeCode, SAVE_MAX_OUTPUT_BYTES } from './cases';

/** The grant of the save cases: the edit grant and the delivery of copies. */
export const SAVE_OPS = [
  'workbook.edit',
  'workbook.read',
  'output.deliver',
] as const satisfies readonly DocumentOperation[];

/** The offers of a refusal that needs a calculation, in any order. */
export const CALCULATION_OFFERS: readonly string[] = Object.freeze([
  'calculate-and-save',
  'stale-save',
]);

/** The header that a copy must have, other than its length and digest. */
export interface CopyRule {
  readonly revision: number;
  readonly caches: 'none' | 'kept';
  readonly incomplete: boolean | null;
}

/** The copy of a revision with no cache write. */
export const unchangedCopy = (revision: number): CopyRule =>
  Object.freeze({ revision, caches: 'none', incomplete: null });
/** The stale copy of a revision with edits that no calculation followed. */
export const keptCopy = (revision: number): CopyRule =>
  Object.freeze({ revision, caches: 'kept', incomplete: true });

/** What the exercise keeps of a delivered copy: its bytes for a reopen, and its digest. */
export interface DeliveredCopy {
  readonly bytes: Uint8Array;
  readonly sha256: string;
}

const SHA256 = /^[0-9a-f]{64}$/;

const isLength = (v: unknown): v is number =>
  typeof v === 'number' && Number.isSafeInteger(v) && v > 0 && v <= SAVE_MAX_OUTPUT_BYTES;

/**
 * Reads one delivered copy to its end and checks it against `rule`. The copy is always released,
 * also after a failed check. A refused save gives `access-refused`; any other difference gives
 * `copy-mismatch`. The bytes stay in memory only for a reopen; no byte or digest leaves the run.
 */
export async function readCopy(
  result: SaveAccessResult,
  rule: CopyRule
): Promise<DeliveredCopy | OutcomeCode> {
  if (!result.ok) return 'access-refused';
  const copy = result.value;
  try {
    const s = copy.status;
    if (
      s.revision !== rule.revision ||
      s.caches !== rule.caches ||
      s.incomplete !== rule.incomplete ||
      s.written !== 0 ||
      s.unresolved !== null ||
      s.listed.length !== 0 ||
      s.uncached !== 0 ||
      !isLength(s.bytes) ||
      typeof s.sha256 !== 'string' ||
      !SHA256.test(s.sha256)
    )
      return 'copy-mismatch';
    const parts: Uint8Array[] = [];
    let length = 0;
    for await (const chunk of copy.chunks) {
      if (!(chunk instanceof Uint8Array)) return 'copy-mismatch';
      parts.push(chunk);
      length += chunk.byteLength;
      // One more byte than the header names is enough to fail: never keep more.
      if (length > s.bytes) return 'copy-mismatch';
    }
    const bytes = new Uint8Array(length);
    let at = 0;
    for (const part of parts) {
      bytes.set(part, at);
      at += part.byteLength;
    }
    const sha256 = createHash('sha256').update(bytes).digest('hex');
    if (copy.refusal() !== null || parts.length !== 1 || length !== s.bytes || sha256 !== s.sha256)
      return 'copy-mismatch';
    return { bytes, sha256 };
  } catch {
    return 'copy-mismatch';
  } finally {
    await copy.release();
  }
}

/** A save that the boundary or the worker refused with `failure` at `stage`, and no copy. */
export function isSaveRefusal(
  result: SaveAccessResult,
  failure: string,
  stage: string,
  offers: readonly string[] = []
): OutcomeCode {
  if (result.ok) {
    void result.value.release();
    return 'answer-mismatch';
  }
  const got = result.offers ?? [];
  return result.failure === failure &&
    result.stage === stage &&
    got.length === offers.length &&
    new Set(got).size === got.length &&
    offers.every((o) => got.includes(o as never))
    ? 'ok'
    : 'answer-mismatch';
}
