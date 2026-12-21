// Shared parts of the isolation harness. The harness runs in a Node.js child, the runtime of
// the server workers, from a bundle that `index.ts` builds. It prints one JSON line per check:
// the check ID, the observed outcome code and the input digest. It prints no path, value or
// message: only the fixed codes and SHA-256 digests below.

import { createHash } from 'node:crypto';

export interface Row {
  readonly check: string;
  readonly actual: string;
  readonly input: string;
}

/** SHA-256 of the check ID and its fixture: bytes, settings, mode and arguments. */
export function inputDigest(check: string, ...parts: (string | Uint8Array | number)[]): string {
  const h = createHash('sha256');
  h.update(check);
  for (const p of parts) {
    h.update('\0');
    h.update(typeof p === 'number' ? String(p) : p);
  }
  return h.digest('hex');
}

/** Yield to the event loop `turns` times, so stream and timer callbacks run. */
export async function turns(n = 8): Promise<void> {
  for (let i = 0; i < n; i++) await new Promise<void>((r) => setImmediate(r));
}

export const sleep = (ms: number): Promise<void> => new Promise((r) => setTimeout(r, ms));

/** Wait until `pred` holds or `ms` passes. Returns whether it holds. */
export async function until(pred: () => boolean, ms: number): Promise<boolean> {
  const end = performance.now() + ms;
  while (!pred()) {
    if (performance.now() > end) return false;
    await sleep(5);
  }
  return true;
}

export const yn = (b: boolean): string => (b ? 'y' : 'n');

/** A recorder of the four byte-link handlers. */
export function handlerCounts() {
  const c = { data: 0, drain: 0, end: 0, error: 0, bytes: [] as number[] };
  return {
    c,
    handlers: {
      data(chunk: Uint8Array) {
        c.data++;
        for (const b of chunk) if (c.bytes.length < 64) c.bytes.push(b);
      },
      drain() {
        c.drain++;
      },
      end() {
        c.end++;
      },
      error() {
        c.error++;
      },
    },
    code: () => `h${c.data}${c.drain}${c.end}${c.error}`,
  };
}

/** A sink of one group of checks. A check that throws records `harness-fault`. */
export class Sink {
  readonly rows: Row[] = [];
  add(check: string, actual: string, input: string): void {
    this.rows.push({ check, actual, input });
  }
  async run(check: string, input: string, fn: () => Promise<string> | string): Promise<void> {
    let actual: string;
    try {
      actual = await fn();
    } catch {
      actual = 'harness-fault';
    }
    this.add(check, actual, input);
  }
}
