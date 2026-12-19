// Trusted synthetic modules that the harness writes into its own temporary directory: the
// payload that the real gate loads through its dynamic import, and the attach tool that the
// real Node.js host runner starts. Both are fixed text, digested into each check input. Both end
// by themselves: every wait has a cap, and the tool exits on its own after 3 seconds at most.

/**
 * The payload. The release mode selects a branch:
 * - 0: resolve with 7 at once (the dynamic import check).
 * - 1: after the link opens, write 1 MiB in one call; resolve with `drains * 10 + flag` at the
 *   second drain, where `flag` is 1 when that write returned false. Cap 3 seconds: 800 + drains.
 * - 2: start the link, count its handler calls on `globalThis`, and never resolve.
 * - 3: as 1 with a 1 KiB write and a cap of 400 milliseconds: no backpressure, no drain.
 */
export const PAYLOAD_SOURCE = `export async function run(control) {
  if (control.mode === 0) return 7;
  const counts = { data: 0, drain: 0, end: 0, error: 0 };
  globalThis.__isolationPayload = counts;
  if (control.mode === 2) {
    control.link.start({
      data() { counts.data++; },
      drain() { counts.drain++; },
      end() { counts.end++; },
      error() { counts.error++; },
    });
    return new Promise(() => {});
  }
  const big = control.mode === 1;
  return new Promise((resolve) => {
    let flag = 0;
    const cap = setTimeout(() => resolve(800 + counts.drain), big ? 3000 : 400);
    control.link.start({
      data() {},
      drain() {
        counts.drain++;
        if (counts.drain === 1) {
          const chunks = big ? Array.from({ length: 16 }, () => new Uint8Array(65536)) : [new Uint8Array(1024)];
          flag = control.link.write(chunks, () => {}) ? 0 : 1;
          return;
        }
        clearTimeout(cap);
        resolve(counts.drain * 10 + flag);
      },
      end() {},
      error() { clearTimeout(cap); resolve(900); },
    });
  });
}
`;

/**
 * The attach tool. It ignores every argument but the last, the container ID, whose first digit
 * selects a branch. It writes `S` to its error output when it is ready.
 * - 1: echo the input to the output; exit 0 when the input ends.
 * - 2: hold the input for 300 milliseconds, then read and drop it; exit 0 when the input ends.
 * - 3: close its input descriptor at once and wait; exit 0 after 1.5 seconds.
 * - 4: write one byte to the output and one to the error output every 10 milliseconds, at most
 *   100 times; exit 0 when the input ends.
 */
export function toolSource(interpreter: string): string {
  return `#!${interpreter}
import { closeSync } from 'node:fs';
const id = process.argv[process.argv.length - 1] ?? '';
const kind = id[0];
setTimeout(() => process.exit(9), 3000).unref();
if (kind !== '3') {
  process.stdin.on('end', () => process.exit(0));
  process.stdin.on('error', () => {});
}
if (kind === '3') {
  closeSync(0);
  process.stderr.write('S');
  setTimeout(() => process.exit(0), 1500);
} else if (kind === '2') {
  process.stdin.pause();
  process.stderr.write('S');
  setTimeout(() => {
    process.stdin.on('data', () => {});
    process.stdin.resume();
  }, 300);
} else if (kind === '4') {
  process.stderr.write('S');
  process.stdin.on('data', () => {});
  let n = 0;
  const t = setInterval(() => {
    process.stdout.write('o');
    process.stderr.write('e');
    if (++n >= 100) clearInterval(t);
  }, 10);
} else {
  process.stderr.write('S');
  process.stdin.on('data', (b) => process.stdout.write(b));
}
`;
}
