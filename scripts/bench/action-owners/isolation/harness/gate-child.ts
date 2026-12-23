// The entry of a Node.js child that runs the real worker gate on the real process effects
// (`processGateIo`), as the bundled worker entry does, with `payload.mjs` beside it. The harness
// adds observers only: listeners that it registers before the gate, and in the intercept modes a
// recorder of `process.exit` and `process.stdout.write`, so the process stays briefly after the
// gate stops and the parent can send more events. Reports go to descriptor 2 synchronously, as
// fixed codes:
// - `L<d><d><d><d>`: listener deltas that `runGate` added for stdout `drain` and stdin `data`,
//   `end` and `error`.
// - `E<end>.<error>`: stdin ended or failed, with the counts so far.
// - `X<code>` and `S`: the gate called exit; the parent may now send events (intercept modes).
// - `I<data>.<end>.<error>.<drain>.<writes>.<exits>.<payload drains>`: what happened after the
//   stop: events that reached the observers, gate writes, further exit calls, payload drains.
//   It follows every event that the mode causes: the input end and the drain in `intercept`, the
//   input error in `intercept-reset`. An event that never comes gives no report, which fails.
//
// Modes (argument 2): `plain`, `reset` (write one byte back into the input socket, so that the
// parent's close resets it), `intercept`, `intercept-reset`.

import { writeSync } from 'node:fs';
import { processGateIo, runGate } from '../../../../../packages/server/src/isolation/gate.ts';

const mode = process.argv[2] ?? 'plain';
const report = (line: string): void => void writeSync(2, `${line}\n`);
const counts = (): number[] => [
  process.stdout.listenerCount('drain'),
  process.stdin.listenerCount('data'),
  process.stdin.listenerCount('end'),
  process.stdin.listenerCount('error'),
];

const seen = { data: 0, end: 0, error: 0, drain: 0 };
let stopped = false;
const after = { data: 0, end: 0, error: 0, drain: 0, writes: 0, exits: 0, payloadDrains: 0 };
let payloadDrainsAtStop = 0;
const payloadDrains = (): number =>
  (globalThis as { __isolationPayload?: { drain: number } }).__isolationPayload?.drain ?? 0;

const realExit = process.exit.bind(process);
const realWrite = process.stdout.write.bind(process.stdout);
const intercept = mode.startsWith('intercept');

let finishing = false;
const finish = (): void => {
  after.payloadDrains = payloadDrains() - payloadDrainsAtStop;
  const a = after;
  report(`I${a.data}.${a.end}.${a.error}.${a.drain}.${a.writes}.${a.exits}.${a.payloadDrains}`);
  setTimeout(() => realExit(2), 20);
};
/**
 * Report after the last expected event, in any order. These observers run before the listeners
 * of the gate, so the report waits until the gate handled that event too.
 */
const settle = (): void => {
  const complete = mode === 'intercept' ? after.end > 0 && after.drain > 0 : after.error > 0;
  if (!complete || finishing) return;
  finishing = true;
  setImmediate(finish);
};

process.stdin.on('data', () => {
  seen.data++;
  if (!stopped) return;
  after.data++;
  // One real drain after the stop: a write larger than the socket buffer while the parent waits.
  if (after.data === 1 && mode === 'intercept') realWrite(new Uint8Array(4 * 1024 * 1024));
});
process.stdin.on('end', () => {
  seen.end++;
  if (stopped) {
    after.end++;
    return settle();
  }
  report(`E${seen.end}.${seen.error}`);
});
process.stdin.on('error', () => {
  seen.error++;
  if (stopped) {
    after.error++;
    return settle();
  }
  report(`E${seen.end}.${seen.error}`);
});
process.stdout.on('drain', () => {
  seen.drain++;
  if (!stopped) return;
  after.drain++;
  settle();
});

if (mode.endsWith('reset')) writeSync(0, 'x');

if (intercept) {
  process.exit = ((code?: number) => {
    if (stopped) {
      after.exits++;
      return undefined as never;
    }
    stopped = true;
    payloadDrainsAtStop = payloadDrains();
    report(`X${code ?? 'n'}`);
    process.stdin.resume();
    report('S');
    return undefined as never;
  }) as typeof process.exit;
  process.stdout.write = ((...args: Parameters<typeof process.stdout.write>) => {
    if (stopped) after.writes++;
    return realWrite(...args);
  }) as typeof process.stdout.write;
}

const before = counts();
runGate(processGateIo(new URL('./payload.mjs', import.meta.url)));
const added = counts().map((n, i) => n - before[i]!);
report(`L${added.join('')}`);
