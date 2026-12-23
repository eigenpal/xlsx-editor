// The inputs of a connected session that the writer has not confirmed, and the settlement of each
// one (its ticket). The bounds follow the server design (section 6): the edit queue of a session
// takes eight batches and 512 KiB, and intake pauses before that limit; one write input is at most
// 256 KiB. Unaccepted input stays on the client.
//
// Every input settles exactly once: confirmed, no-op, kept for correction, cancelled before it was
// sent, or disposed with the session. An input in flight can have been applied, so a cancel only
// marks it; its receipt or refusal settles it.

import type {
  CommandMessage,
  ConnectionCommand,
  ConnectionFault,
  ConnectionRefusalCode,
  InputOutcome,
  InputSettlement,
  UnconfirmedInput,
} from './types.ts';

/** The most inputs that wait for the writer: the server's edit queue takes eight batches. */
export const MAX_PENDING_INPUTS = 8;
/** The most encoded bytes that wait for the writer: 512 KiB per session. */
export const MAX_PENDING_BYTES = 512 * 1024;
/** The largest encoded command: the writer reads at most 256 KiB of input. */
export const MAX_COMMAND_BYTES = 256 * 1024;
/** The most ops of one command: the writer refuses more (`MAX_OPS` of the server contract). */
export const MAX_COMMAND_OPS = 1_024;
/** The most inputs kept for correction, together with those that wait. */
export const MAX_UNCONFIRMED_INPUTS = 64;

/** UTF-8 bytes of a text: at most three for each UTF-16 code unit. */
const textBytes = (n: number) => 3 * n;
const COMMAND_OVERHEAD = 64;
const OP_OVERHEAD = 32;
const SELECTION_OVERHEAD = 64;
const RANGE_BYTES = 32;

/**
 * An upper bound of the encoded size of `command`. The walk stops as soon as the bound passes
 * `cap`, so its cost is bounded by `cap`, never by the length of the command.
 */
export function estimateCommandBytes(command: ConnectionCommand, cap = MAX_COMMAND_BYTES): number {
  let n = COMMAND_OVERHEAD;
  if (command.kind !== 'edit') return n;
  for (const sel of [command.selectionBefore, command.selectionAfter]) {
    if (sel)
      n +=
        SELECTION_OVERHEAD + textBytes(sel.sheet.length) + RANGE_BYTES * (sel.ranges?.length ?? 1);
  }
  for (const op of command.ops) {
    if (n > cap) return n;
    n += OP_OVERHEAD + textBytes(op.sheet.length + op.ref.length);
    if (op.op === 'clearValues') continue;
    const v = op.value;
    const value =
      v.type === 'string'
        ? textBytes(v.value.length)
        : v.type === 'formula'
          ? textBytes(v.text.length)
          : v.type === 'date'
            ? textBytes(v.iso.length)
            : 24;
    n += value;
  }
  return n;
}

/** Reasons after which the writer can have applied the input. */
const UNKNOWN_OUTCOME: ReadonlySet<string> = new Set([
  'request-expired',
  'retry-exhausted',
  'generation-changed',
]);

/** Whether the writer can have applied an input that left with `reason`. */
export const mightHaveApplied = (reason: string): boolean => UNKNOWN_OUTCOME.has(reason);

/** The revisions of a receipt: the base of the command and the revision after it. */
export interface Revisions {
  readonly baseRevision: number | null;
  readonly revision: number | null;
}
const NO_REVISIONS: Revisions = Object.freeze({ baseRevision: null, revision: null });

export interface Input {
  readonly inputId: number;
  readonly command: ConnectionCommand;
  readonly bytes: number;
  cancelRequested: boolean;
  sends: number;
  /** A gap can return this input to the queue. Only explicit resync resets its budget. */
  attempts: number;
}

export interface InFlight {
  readonly input: Input;
  readonly message: CommandMessage;
  timer: { handle: unknown } | undefined;
}

export type Admission =
  | { readonly ok: true; readonly input: Input }
  | { readonly ok: false; readonly code: ConnectionFault };

export class InputBook {
  #queue: Input[] = [];
  #inFlight: InFlight | null = null;
  #kept: UnconfirmedInput[] = [];
  #bytes = 0;
  #next = 1;
  #settled: InputSettlement[] = [];

  get inFlight(): InFlight | null {
    return this.#inFlight;
  }
  get queued(): readonly Input[] {
    return this.#queue;
  }
  get kept(): readonly UnconfirmedInput[] {
    return this.#kept;
  }
  /** Inputs that wait: queued and in flight. */
  get waiting(): number {
    return this.#queue.length + (this.#inFlight ? 1 : 0);
  }
  get bytes(): number {
    return this.#bytes;
  }

  /** Take a command into the queue, or refuse it before anything is kept. */
  admit(command: ConnectionCommand, bytes: number): Admission {
    const ops = command.kind === 'edit' ? command.ops.length : 0;
    if (!Number.isFinite(bytes) || bytes > MAX_COMMAND_BYTES || ops > MAX_COMMAND_OPS)
      return { ok: false, code: 'command-too-large' };
    const size = Math.max(0, Math.ceil(bytes));
    if (
      this.waiting >= MAX_PENDING_INPUTS ||
      this.#bytes + size > MAX_PENDING_BYTES ||
      this.waiting + this.#kept.length >= MAX_UNCONFIRMED_INPUTS
    )
      return { ok: false, code: 'queue-full' };
    const input: Input = {
      inputId: this.#next++,
      command,
      bytes: size,
      cancelRequested: false,
      sends: 0,
      attempts: 0,
    };
    this.#queue.push(input);
    this.#bytes += size;
    return { ok: true, input };
  }

  /** Move the oldest queued input into flight with its message; one input flies at a time. */
  fly(build: (input: Input) => CommandMessage): InFlight | null {
    if (this.#inFlight) return null;
    const input = this.#queue.shift();
    if (!input) return null;
    this.#inFlight = { input, message: build(input), timer: undefined };
    return this.#inFlight;
  }

  /** The input in flight goes back to the front of the queue: nothing was applied. */
  land(): void {
    const flying = this.#inFlight;
    if (!flying) return;
    this.#inFlight = null;
    this.#queue.unshift(flying.input);
  }

  /** The writer answered the input in flight. */
  settleInFlight(
    outcome: InputOutcome,
    reason: ConnectionRefusalCode | ConnectionFault | null = null,
    revisions: Revisions = NO_REVISIONS
  ): void {
    const flying = this.#inFlight;
    if (!flying) return;
    this.#inFlight = null;
    this.#settle(flying.input, outcome, reason, revisions);
    if (outcome !== 'confirmed' && outcome !== 'disposed')
      this.#holdHistoryAfter(flying.input.inputId);
  }

  /** Keep every waiting input for correction, such as after a change of generation. */
  keepAll(reason: ConnectionFault): void {
    const queued = this.#queue.splice(0);
    if (this.#inFlight) this.settleInFlight('kept', reason);
    for (const input of queued) this.#settle(input, 'kept', reason);
  }

  /**
   * Cancel an input: a queued one settles `cancelled`, a kept one leaves the list, and one in
   * flight is only marked. Returns whether the input left.
   */
  cancel(inputId: number): boolean {
    const flying = this.#inFlight;
    if (flying?.input.inputId === inputId) {
      flying.input.cancelRequested = true;
      return false;
    }
    const at = this.#queue.findIndex((i) => i.inputId === inputId);
    if (at >= 0) {
      this.#settle(this.#queue.splice(at, 1)[0]!, 'cancelled', null);
      this.#holdHistoryAfter(inputId);
      return true;
    }
    const kept = this.#kept.length;
    this.#kept = this.#kept.filter((i) => i.inputId !== inputId);
    return kept !== this.#kept.length;
  }

  /** A missing step changes the meaning of every later undo and redo.
   * Keep those steps for correction. Independent cell writes can still proceed. */
  #holdHistoryAfter(inputId: number): void {
    this.#queue = this.#queue.filter((input) => {
      if (input.inputId <= inputId || input.command.kind === 'edit') return true;
      this.#settle(input, 'kept', 'history-base-changed');
      return false;
    });
  }

  /** Cancel every queued input; returns how many. */
  cancelQueued(): number {
    const queued = this.#queue.splice(0);
    for (const input of queued) this.#settle(input, 'cancelled', null);
    return queued.length;
  }

  /** The session ended: every waiting input settles `disposed`, and the kept list empties. */
  dispose(): void {
    if (this.#inFlight) this.settleInFlight('disposed');
    for (const input of this.#queue.splice(0)) this.#settle(input, 'disposed', null);
    this.#kept = [];
  }

  /** The settlements since the last call, in order. */
  drain(): InputSettlement[] {
    const out = this.#settled;
    this.#settled = [];
    return out;
  }

  #settle(
    input: Input,
    outcome: InputOutcome,
    reason: ConnectionRefusalCode | ConnectionFault | null,
    revisions: Revisions = NO_REVISIONS
  ): void {
    this.#bytes -= input.bytes;
    // A definite refusal of an input that the user asked to cancel is not kept: it was never
    // applied. An input whose outcome is unknown stays kept, cancel or not.
    const unknown = reason !== null && UNKNOWN_OUTCOME.has(reason);
    const final = outcome === 'kept' && input.cancelRequested && !unknown ? 'cancelled' : outcome;
    if (final === 'kept')
      this.#kept.push(Object.freeze({ inputId: input.inputId, command: input.command, reason }));
    this.#settled.push(
      Object.freeze({
        inputId: input.inputId,
        command: input.command,
        outcome: final,
        reason,
        cancelRequested: input.cancelRequested,
        ...(final === 'confirmed' || final === 'no-op' ? revisions : NO_REVISIONS),
      })
    );
  }
}
