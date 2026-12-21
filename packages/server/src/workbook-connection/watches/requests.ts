/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The reader of watch messages from an audit client (`types.ts`). Every message is untrusted: a
 * plain object with exactly the keys of its kind, each an own data property, each value in its
 * bound. Anything else gives `null`. A getter is never called, and a key of the prototype chain
 * is never read. The copy holds primitives only.
 */
import type { BridgeRange } from '../contract';
import { MAX_WATCH_CREDIT, type WatchClientMessage } from './types';

/** The grid bounds of the store, 0-based inclusive (1,048,576 rows and 16,384 columns). */
const MAX_ROW = 1_048_575;
const MAX_COL = 16_383;
/** The longest sheet name that the store keeps (`x:sheet/@name`). */
const MAX_SHEET_NAME = 32_767;
const U32_MAX = 0xffff_ffff;

const isU32 = (v: unknown): v is number =>
  typeof v === 'number' && Number.isInteger(v) && v >= 0 && v <= U32_MAX;

/** The own data properties of a plain object, or `null`: no getter, no prototype key. */
function fields(raw: unknown, keys: readonly string[], optional: readonly string[] = []) {
  if (raw === null || typeof raw !== 'object' || Array.isArray(raw)) return null;
  const proto = Object.getPrototypeOf(raw) as unknown;
  if (proto !== Object.prototype && proto !== null) return null;
  const own = Reflect.ownKeys(raw);
  const out = new Map<string, unknown>();
  for (const key of own) {
    if (typeof key !== 'string' || (!keys.includes(key) && !optional.includes(key))) return null;
    const d = Object.getOwnPropertyDescriptor(raw, key);
    if (!d || !('value' in d)) return null;
    out.set(key, d.value);
  }
  for (const key of keys) if (!out.has(key)) return null;
  return out;
}

function range(raw: unknown): BridgeRange | null {
  const f = fields(raw, ['top', 'left', 'bottom', 'right']);
  if (!f) return null;
  const [top, left, bottom, right] = ['top', 'left', 'bottom', 'right'].map((k) => f.get(k));
  if (!isU32(top) || !isU32(bottom) || !isU32(left) || !isU32(right)) return null;
  if (top > bottom || left > right || bottom > MAX_ROW || right > MAX_COL) return null;
  return Object.freeze({ top, left, bottom, right });
}

/** The checked copy of one client message, or `null`. */
export function readWatchMessage(raw: unknown): WatchClientMessage | null {
  if (raw === null || typeof raw !== 'object') return null;
  const kind = Object.getOwnPropertyDescriptor(raw, 'kind');
  if (!kind || !('value' in kind)) return null;
  switch (kind.value) {
    case 'watch': {
      const f = fields(raw, ['kind', 'watchId', 'sheet', 'range', 'credit'], ['replaces']);
      if (!f) return null;
      const watchId = f.get('watchId');
      const sheet = f.get('sheet');
      const credit = f.get('credit');
      const area = range(f.get('range'));
      if (!isU32(watchId) || watchId < 1 || area === null) return null;
      if (typeof sheet !== 'string' || sheet.length < 1 || sheet.length > MAX_SHEET_NAME)
        return null;
      if (!isU32(credit) || credit < 1 || credit > MAX_WATCH_CREDIT) return null;
      if (!f.has('replaces'))
        return Object.freeze({ kind: 'watch', watchId, sheet, range: area, credit });
      const replaces = f.get('replaces');
      if (!isU32(replaces) || replaces < 1 || replaces >= watchId) return null;
      return Object.freeze({ kind: 'watch', watchId, sheet, range: area, credit, replaces });
    }
    case 'unwatch': {
      const f = fields(raw, ['kind', 'watchId']);
      const watchId = f?.get('watchId');
      if (!f || !isU32(watchId) || watchId < 1) return null;
      return Object.freeze({ kind: 'unwatch', watchId });
    }
    case 'watch-ack': {
      const f = fields(raw, ['kind', 'watchId', 'version', 'sequence']);
      if (!f) return null;
      const watchId = f.get('watchId');
      const version = f.get('version');
      const sequence = f.get('sequence');
      if (!isU32(watchId) || !isU32(version) || !isU32(sequence)) return null;
      return Object.freeze({ kind: 'watch-ack', watchId, version, sequence });
    }
    case 'watch-resync': {
      const f = fields(raw, ['kind', 'watchId', 'version']);
      if (!f) return null;
      const watchId = f.get('watchId');
      const version = f.get('version');
      if (!isU32(watchId) || watchId < 1 || !isU32(version)) return null;
      return Object.freeze({ kind: 'watch-resync', watchId, version });
    }
    default:
      return null;
  }
}
