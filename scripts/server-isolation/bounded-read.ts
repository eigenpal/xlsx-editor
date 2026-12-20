// Bounded reads of the guarded host runs (server-workbook-calculation, tasks 1.3 and 1.4).
// Development-only harness code. It imports only Node.js built-ins, so a study supervisor bundle
// can use it. Each read opens a regular file without following a link and caps the bytes before
// and during the read, so a growing file cannot pass the cap.
import {
  closeSync,
  constants as fsConstants,
  fstatSync,
  lstatSync,
  openSync,
  readSync,
  realpathSync,
} from 'node:fs';
import { dirname, resolve } from 'node:path';

export type FileRead =
  | { readonly ok: true; readonly bytes: Buffer }
  | { readonly ok: false; readonly reason: 'missing' | 'not-regular' | 'too-large' };

/** Read one regular file, not a link, of at most `maxBytes`. */
export function readRegularFile(path: string, maxBytes: number): FileRead {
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
    return { ok: true, bytes: buf.subarray(0, used) };
  } finally {
    closeSync(fd);
  }
}

export type RunFileRead =
  | { readonly ok: true; readonly text: string; readonly bytes: Buffer }
  | {
      readonly ok: false;
      readonly reason: 'missing' | 'outside-run' | 'not-regular' | 'too-large';
    };

/**
 * Read a file of one run: a regular file directly in the run directory, and the run directory is
 * no link. Then the same checks as `readRegularFile`.
 */
export function readRunFile(path: string, runDir: string, maxBytes: number): RunFileRead {
  const dir = resolve(runDir);
  try {
    if (realpathSync(dir) !== dir) return { ok: false, reason: 'outside-run' };
  } catch {
    return { ok: false, reason: 'outside-run' };
  }
  if (dirname(resolve(path)) !== dir) return { ok: false, reason: 'outside-run' };
  const read = readRegularFile(path, maxBytes);
  return read.ok ? { ok: true, text: read.bytes.toString('utf8'), bytes: read.bytes } : read;
}
