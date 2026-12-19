// The entry of the isolation harness, bundled by `index.ts` and run by Node.js, the runtime of
// the server workers. Arguments: the groups to run, `core` and or `server`. It writes its fixed
// payload and attach tool beside itself, runs the checks, and prints one JSON line per check,
// then `{"end":<rows>}`. It prints nothing else on its output.

import { chmodSync, writeFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { Sink } from './common.ts';
import { PAYLOAD_SOURCE, toolSource } from './fixtures.ts';
import { gateIoServer } from './gate-io.ts';
import { hostServer } from './host.ts';
import { isolationCore, isolationServer } from './isolation.ts';
import { transportCore, transportServer } from './transport.ts';

const groups = new Set(process.argv.slice(2));
const dir = dirname(fileURLToPath(import.meta.url));
const sink = new Sink();

if (groups.has('core')) {
  await transportCore(sink);
  await isolationCore(sink);
}
if (groups.has('server')) {
  writeFileSync(join(dir, 'payload.mjs'), PAYLOAD_SOURCE, { mode: 0o600 });
  const tool = join(dir, 'tool.mjs');
  const toolText = toolSource(process.execPath);
  writeFileSync(tool, toolText, { mode: 0o700 });
  chmodSync(tool, 0o700);
  await transportServer(sink);
  await isolationServer(sink);
  await gateIoServer(sink, { entry: join(dir, 'gate-child.mjs'), dir });
  // The interpreter line names a local path: digest the tool body without it.
  await hostServer(sink, tool, toolSource('node'));
}

for (const row of sink.rows) process.stdout.write(`${JSON.stringify(row)}\n`);
// Exit after the last line: a child or timer that a check left must not hold the harness.
process.stdout.write(`${JSON.stringify({ end: sink.rows.length })}\n`, () => process.exit(0));
