// The bounded diagnostics of the route checks. A stderr line names the adapter, the state, the
// fixed case ID and one failure code of `FAILURE_CODES`, never an error message: a message can
// hold a path, workbook text or a value from the command line (diagnostic contract, "Evidence
// boundaries"). `release.test.ts` checks the rules.

import type { RouteAdapter, RouteState } from './types.ts';

/** Every failure code that a diagnostic line can hold. */
export const FAILURE_CODES = [
  'unknown-argument',
  'repeated-flag',
  'bad-adapter',
  'bad-state',
  'package-unreadable',
  'offline-not-proved',
  'setup-no-bytes',
  'setup-refused',
  'setup-fault',
  'setup-selection',
  'setup-undo-refused',
  'setup-view-refused',
  'no-bytes',
  'slot-no-box',
  'page-errors',
  'watchdog',
  'timeout',
  'several-failures',
  'unexpected',
] as const;

export type FailureCode = (typeof FAILURE_CODES)[number];

/** An error of the suite itself, with its code. The message is for a debugger, never logged. */
export class RouteFailure extends Error {
  constructor(
    readonly code: FailureCode,
    message: string
  ) {
    super(message);
    this.name = 'RouteFailure';
  }
}

/** The code of any error: its own code, or a class that names no text of it. */
export function failureCode(error: unknown): FailureCode {
  if (error instanceof RouteFailure) return error.code;
  if (error instanceof AggregateError) return 'several-failures';
  if (error instanceof Error && error.name === 'TimeoutError') return 'timeout';
  return 'unexpected';
}

/** The token of a diagnostic field: the value when it is a short safe token, else `invalid`. */
export function token(value: string): string {
  return /^[a-z][a-z0-9:.+-]{0,63}$/i.test(value) ? value : 'invalid';
}

/** The diagnostic line of one failed case. */
export function caseLine(
  adapter: RouteAdapter,
  state: RouteState,
  check: string,
  code: FailureCode
): string {
  return `${token(adapter)} ${token(state)} ${token(check)}: error ${code}`;
}
