#!/usr/bin/env bun
// Start a guarded writer and the static client for the synthetic quantity
// workbook. The browser never receives an operator pin or a writer grant.
import { spawn } from 'node:child_process';
import { createServer } from 'node:net';
import { once } from 'node:events';
import { fileURLToPath } from 'node:url';
import { setTimeout as delay } from 'node:timers/promises';
import { parseStudyArgs } from '../server-isolation/study';
import { API_PORT, BASE, ORIGIN, UI_PORT, SESSION_MS } from './cases';
import { ROUTES } from './transport/protocol';

const fromHere = (path: string) => fileURLToPath(new URL(path, import.meta.url));
const root = fromHere('../../');
const usage =
  'bun run demo:connected --seccomp <file> --seccomp-sha256 <hex> --profile-sha256 <hex>';

export function demoArgs(args: readonly string[]) {
  const argv = ['--kind', 'connected', ...args];
  const parsed = parseStudyArgs(argv);
  return parsed.ok && parsed.value.kind === 'connected' && !parsed.value.cases.length ? argv : null;
}

async function checkPort(port: number) {
  const s = createServer();
  try {
    s.listen({ host: '127.0.0.1', port, exclusive: true });
    await once(s, 'listening');
  } finally {
    if (s.listening) await new Promise<void>((resolve) => s.close(() => resolve()));
  }
}

// A preflight request does not claim the session's single attachment.
async function waitForHost(done: Promise<number>): Promise<boolean> {
  const settled = done.then(() => true);
  for (let i = 0; i < 180; i++) {
    if (await Promise.race([settled, delay(250, false)])) return false;
    try {
      const probe = await fetch(BASE + ROUTES.attach, {
        method: 'OPTIONS',
        headers: { origin: ORIGIN },
        redirect: 'error',
        signal: AbortSignal.timeout(1000),
      });
      if (probe.status === 204 && probe.headers.get('access-control-allow-origin') === ORIGIN)
        return true;
    } catch {
      /* The guarded session can still be starting. */
    }
  }
  return false;
}

export async function demo(args: readonly string[]) {
  if (args.length === 1 && args[0] === '--help') {
    console.log(usage);
    return 0;
  }
  const argv = demoArgs(args);
  if (!argv) {
    console.error(usage);
    return 2;
  }
  await checkPort(API_PORT);
  await checkPort(UI_PORT);
  const { build, preview } = await import('vite');
  const vite = { configFile: fromHere('page/vite.config.ts'), logLevel: 'error' as const };
  await build(vite);
  const page = await preview(vite);
  // Keep the worker launcher alive through its final report and cleanup.
  // End session detaches the browser. Without a client the session expires.
  const remind = () =>
    console.info('Select End session in the workbook. The server will stop after cleanup.');
  process.on('SIGINT', remind);
  try {
    const child = spawn(process.execPath, [fromHere('../server-isolation/study.ts'), ...argv], {
      cwd: root,
      stdio: ['ignore', 'inherit', 'inherit'],
      detached: true,
    });
    const done = new Promise<number>((resolve, reject) => {
      child.once('error', reject);
      child.once('exit', (code) => resolve(code ?? 1));
    });
    if (await waitForHost(done)) {
      console.log('Open one client only. Select End session when you finish.');
      console.log('React  ' + ORIGIN + '/');
      console.log('Vue    ' + ORIGIN + '/?adapter=vue');
      console.log('The session expires in ' + SESSION_MS / 60_000 + ' minutes.');
    } else if (child.exitCode === null && !child.signalCode) {
      console.error(
        'The writer did not become ready in time. Waiting for the guarded run to finish.'
      );
    }
    return await done;
  } finally {
    process.off('SIGINT', remind);
    await page.close();
  }
}

if (import.meta.main) {
  try {
    process.exitCode = await demo(process.argv.slice(2));
  } catch {
    console.error(
      'Could not start the connected example. Check the dependencies and local ports ' +
        UI_PORT +
        ' and ' +
        API_PORT +
        '.'
    );
    process.exitCode = 1;
  }
}
