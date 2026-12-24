/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Fixed maps from the codes of the supervised access facade, the writer and the authority to the
 * codes of the connected session. Each map reads a code and gives a code: no text of a worker, a
 * host or a file passes. A code that a map does not know gives the safe answer: a definite
 * refusal that keeps the input (`closed`), never a retry loop and never a value.
 */
import type {
  BridgeCalculationState,
  BridgeRefusalCode,
  CalculationReason,
  ViewRefusalCode,
} from './contract';
import type { BridgeCalculationResult } from './ports';

/** Authority codes after which the grant of the session is gone: the client stops sending. */
const DENIED: ReadonlyMap<string, 'unauthorized' | 'revoked' | 'expired'> = new Map<
  string,
  'unauthorized' | 'revoked' | 'expired'
>([
  ['revoked', 'revoked'],
  ['expired', 'expired'],
  ['unknown-grant', 'unauthorized'],
  ['invalid-identity', 'unauthorized'],
  ['invalid-scope', 'unauthorized'],
  ['invalid-time', 'unauthorized'],
  ['clock-invalid', 'unauthorized'],
  ['not-yet-valid', 'unauthorized'],
  ['decision-unknown', 'unauthorized'],
  ['decision-released', 'unauthorized'],
]);

/** Codes that name an operation or document that the grant does not cover. */
const FORBIDDEN = new Set([
  'operation-not-granted',
  'source-not-granted',
  'document-mismatch',
  'tenant-mismatch',
  'wrong-principal',
]);

/** Codes after which the bound session does not answer again. */
const CLOSED = new Set([
  'unknown-session',
  'session-closed',
  'session-released',
  'session-reloaded',
  'close-failed',
  'lease-lost',
  'quarantined',
  'attempts',
]);

/** Codes of a definite refusal of transient work: nothing applied, the same request may go again. */
const TRANSIENT = new Set([
  'busy',
  'document-busy',
  'capacity',
  'write-capacity',
  'cancelled',
  'backend-failed',
  'cpu-limit',
  'memory-limit',
  'pids-limit',
  'cpu-budget',
  'elapsed-budget',
  'budget-exhausted',
  'maintenance-budget',
  'memory-soft-limit',
  'memory-unmeasured',
  'retry-rate',
  'ledger-full',
]);

/** The denial that an access failure means, or `null` when the grant still stands. */
export function deniedOf(failure: string): 'unauthorized' | 'revoked' | 'expired' | null {
  return DENIED.get(failure) ?? null;
}

export function isTransient(failure: string): boolean {
  return TRANSIENT.has(failure);
}

/**
 * The refusal of a command from an access failure that is not `uncertain`: the facade refuses
 * definitely before the commit check, so nothing was applied and the request id stays free.
 */
export function commandRefusalOf(failure: string): BridgeRefusalCode {
  if (FORBIDDEN.has(failure)) return 'forbidden';
  if (TRANSIENT.has(failure)) return 'busy';
  if (failure === 'invalid-request') return 'malformed';
  if (failure === 'limit-exceeded') return 'too-large';
  return 'closed';
}

/** The writer refusals (`PROCESSOR_REFUSALS` of the write envelope) as connection codes. */
const WRITER: ReadonlyMap<string, BridgeRefusalCode> = new Map<string, BridgeRefusalCode>([
  ['malformed', 'malformed'],
  ['too-large', 'too-large'],
  ['unsupported-operation', 'unsupported-operation'],
  ['internal-operation', 'internal-operation'],
  ['mixed-sheets', 'mixed-sheets'],
  ['too-many-ranges', 'too-many-ranges'],
  // The digest port failed before anything applied: the same request may go again.
  ['digest-failed', 'busy'],
  ['stale-generation', 'stale-generation'],
  ['request-gap', 'request-gap'],
  ['request-reused', 'request-reused'],
  ['request-expired', 'request-expired'],
  ['stale-revision', 'stale-revision'],
  ['busy', 'busy'],
  ['closed', 'closed'],
  ['store-refused', 'store-refused'],
  ['too-many-ops', 'too-large'],
  ['disposed', 'closed'],
  ['diverged', 'closed'],
  ['revision-limit', 'closed'],
]);

export function writerRefusalOf(code: string): BridgeRefusalCode {
  return WRITER.get(code) ?? 'closed';
}

/** The refusal of a view from an access failure that is neither transient nor a denial. */
export function viewRefusalOf(failure: string): ViewRefusalCode {
  if (FORBIDDEN.has(failure)) return 'forbidden';
  if (CLOSED.has(failure)) return 'closed';
  return 'unavailable';
}

/** The reason of a calculation that gave no result, from the host's code. */
function calculationReasonOf(code: string | undefined): CalculationReason | undefined {
  if (code === undefined) return undefined;
  if (FORBIDDEN.has(code) || DENIED.has(code)) return 'forbidden';
  if (code === 'busy' || code === 'document-busy' || code === 'capacity') return 'busy';
  if (TRANSIENT.has(code) || code === 'limit-exceeded' || code === 'work-limit') return 'limits';
  return 'unavailable';
}

/**
 * The reason that a published calculation left formulas without a result, from the diagnostic of
 * the run. Ignore unknown codes and keep the published results.
 */
export function partialReasonOf(code: unknown): CalculationReason | undefined {
  if (code === 'work-limit') return 'limits';
  return code === 'text-conversion' ? code : undefined;
}

/** No publication. Keep the failure state when known. Drop any unrecognized data. */
export function calculationFailureOf(result: BridgeCalculationResult): {
  state: BridgeCalculationState;
  reason: CalculationReason | undefined;
} {
  if (result?.ok !== false) return { state: 'failed', reason: undefined };
  const state = (['unsupported', 'cancelled', 'failed', 'stale'] as const).includes(result.state)
    ? result.state
    : 'failed';
  return {
    state,
    reason: calculationReasonOf(typeof result.code === 'string' ? result.code : undefined),
  };
}

/** Earlier clients reject the whole message for an unknown reason. Keep their results. */
export function clientReasonOf(
  reason: CalculationReason | undefined,
  acceptsTextConversion: boolean
): CalculationReason | undefined {
  return reason === 'text-conversion' && !acceptsTextConversion ? undefined : reason;
}
