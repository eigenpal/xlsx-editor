// Bounded JSON reads and plain-object helpers of the failure harness (server-workbook-calculation
// task 1.4). Every file is attacker-shaped data: a regular file, not a link, read with a cap.
import {
  closeSync,
  constants as fsConstants,
  fstatSync,
  lstatSync,
  openSync,
  readSync,
} from 'node:fs';

export type JsonRead =
  | { readonly ok: true; readonly value: unknown }
  | { readonly ok: false; readonly reason: 'missing' | 'not-regular' | 'too-large' | 'malformed' };

/**
 * Read one JSON file: a regular file, not a link, at most `maxBytes`. The size is checked before
 * and during the read, so a growing file cannot pass the cap.
 */
export function readBoundedJson(path: string, maxBytes: number): JsonRead {
  let st;
  try {
    st = lstatSync(path);
  } catch {
    return { ok: false, reason: 'missing' };
  }
  if (!st.isFile()) return { ok: false, reason: 'not-regular' };
  if (st.size > maxBytes) return { ok: false, reason: 'too-large' };
  let fd: number;
  try {
    fd = openSync(path, fsConstants.O_RDONLY | fsConstants.O_NOFOLLOW);
  } catch {
    return { ok: false, reason: 'not-regular' };
  }
  let text: string;
  try {
    if (!fstatSync(fd).isFile()) return { ok: false, reason: 'not-regular' };
    const buf = Buffer.alloc(maxBytes + 1);
    let used = 0;
    for (;;) {
      const n = readSync(fd, buf, used, buf.length - used, null);
      if (n === 0) break;
      used += n;
      if (used > maxBytes) return { ok: false, reason: 'too-large' };
    }
    text = buf.subarray(0, used).toString('utf8');
  } finally {
    closeSync(fd);
  }
  try {
    return { ok: true, value: JSON.parse(text) as unknown };
  } catch {
    return { ok: false, reason: 'malformed' };
  }
}

export type Rec = Readonly<Record<string, unknown>>;

export function rec(value: unknown): Rec | null {
  return value !== null && typeof value === 'object' && !Array.isArray(value)
    ? (value as Rec)
    : null;
}

export function own(r: Rec | null, key: string): unknown {
  return r !== null && Object.prototype.hasOwnProperty.call(r, key) ? r[key] : undefined;
}
