/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The bounds of the command boundary. Every count is fixed before any input is read, and each
 * limit has a hard ceiling that a host cannot raise.
 */

export interface CommandLimits {
  /** The most bytes of one encoded command from a client. */
  readonly maxInputBytes: number;
  /** The most operations in one edit batch. */
  readonly maxOps: number;
  /** The most bytes of one persisted record: one journal frame payload holds it. */
  readonly maxRecordBytes: number;
  /** The receipts that a session keeps for retries. Older request ids are expired. */
  readonly receiptWindow: number;
  /** The most characters of an opaque session generation. */
  readonly maxGenerationLength: number;
}

const KiB = 1024;

export const DEFAULT_COMMAND_LIMITS: CommandLimits = Object.freeze({
  maxInputBytes: 256 * KiB,
  maxOps: 1024,
  maxRecordBytes: 512 * KiB,
  receiptWindow: 1024,
  maxGenerationLength: 64,
});

/** The hard ceilings. A record stays below one 1 MiB storage chunk with its frame header. */
const CEILINGS: CommandLimits = Object.freeze({
  maxInputBytes: 512 * KiB,
  maxOps: 4096,
  maxRecordBytes: 1024 * KiB - 4 * KiB,
  receiptWindow: 4096,
  maxGenerationLength: 256,
});

const KEYS = Object.freeze(Object.keys(DEFAULT_COMMAND_LIMITS) as (keyof CommandLimits)[]);

/**
 * Validated limits: the defaults with the given overrides. `null` for an unknown key, or for a value
 * that is not a positive safe integer or is above its ceiling. The record must hold the largest
 * input, so `maxRecordBytes` must not be below `maxInputBytes`.
 */
export function commandLimits(overrides: unknown = {}): CommandLimits | null {
  if (typeof overrides !== 'object' || overrides === null || Array.isArray(overrides)) return null;
  const given = overrides as Readonly<Record<string, unknown>>;
  for (const key of Object.keys(given)) {
    if (!(KEYS as readonly string[]).includes(key)) return null;
  }
  const out: Record<string, number> = Object.create(null) as Record<string, number>;
  for (const key of KEYS) {
    const value = Object.prototype.hasOwnProperty.call(given, key)
      ? given[key]
      : DEFAULT_COMMAND_LIMITS[key];
    if (typeof value !== 'number' || !Number.isSafeInteger(value) || value < 1) return null;
    if (value > CEILINGS[key]) return null;
    out[key] = value;
  }
  if (out.maxRecordBytes! < out.maxInputBytes!) return null;
  return Object.freeze({
    maxInputBytes: out.maxInputBytes!,
    maxOps: out.maxOps!,
    maxRecordBytes: out.maxRecordBytes!,
    receiptWindow: out.receiptWindow!,
    maxGenerationLength: out.maxGenerationLength!,
  });
}
