// Count the listeners on the host, session and participant signals while the
// worker holds a reply. All three must be released before a late abort.
// This checks scheduling only. The in-process worker uses a synthetic workbook.
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { fixture } from '../../../../packages/server/src/authority/__tests__/support.ts';
import { input } from '../../../../packages/server/src/supervisor/__tests__/writer-host.ts';
import { calculationWriterHost } from '../../../../packages/server/src/supervisor/__tests__/calculation-writer-host.ts';
import type { WorkbookSupervisor } from '../../../../packages/server/src/supervisor/supervisor.ts';
import { attachWorkbookEdits } from '../../../../packages/server/src/workbook-access/supervised-edits.ts';
import {
  abortListeners,
  code,
  runCase,
  settledOf,
  type Observation,
} from '../supervisor/observe.ts';
import { harnessDigest, ROOT } from '../supervisor/harness.ts';
import { HOST, JOIN, SESSION } from './calculation-sites.ts';

const BOOK = 'fixtures/items/items-manual.xlsx';
export const SIGNAL_HARNESS_FILES = [
  'scripts/bench/action-owners/workbook-read/calculation-sites.ts',
  'scripts/bench/action-owners/workbook-read/calculation-checks.ts',
  'scripts/bench/action-owners/workbook-read/index.ts',
  'scripts/bench/action-owners/supervisor/observe.ts',
  'scripts/bench/action-owners/supervisor/harness.ts',
  'packages/server/src/authority/__tests__/support.ts',
  'packages/server/src/supervisor/__tests__/writer-host.ts',
  'packages/server/src/supervisor/__tests__/calculation-writer-host.ts',
  'scripts/bench/action-owners/workbook-read/session-checks.ts',
  'packages/server/src/supervisor/__tests__/fakes.ts',
  BOOK,
];
export const signalDigest = () => harnessDigest(SIGNAL_HARNESS_FILES);
export const loadedSignalDigest = signalDigest();
const bytes = new Uint8Array(readFileSync(join(ROOT, BOOK)));
const request = {
  revision: 1,
  job: 'explicit',
  mode: 'manual',
  scope: { kind: 'workbook' },
} as const;

type Mode = 'abort' | 'close' | 'late' | 'reopen' | 'dispose' | 'before';
const count = (signal: AbortSignal) => abortListeners(signal).length;

async function observe(mode: Mode, omitStop = false) {
  const sessions: AbortSignal[] = [];
  const participants: AbortSignal[] = [];
  let runs = 0;
  let hold = true;
  const host = calculationWriterHost({
    extra: (worker) => ({
      calculate: async (ctx) => {
        runs++;
        const reply = await worker.calculate(ctx);
        if (hold) host.exec.workers.at(-1)!.pair.hold('a', true);
        return reply;
      },
    }),
  });
  const supervisor = new Proxy(host.supervisor, {
    get(target, key) {
      if (key === 'open')
        return (r: Parameters<WorkbookSupervisor['open']>[0]) => {
          if (r.signal) sessions.push(r.signal);
          return target.open(r);
        };
      if (key === 'calculate')
        return (r: Parameters<WorkbookSupervisor['calculate']>[0]) => {
          participants.push(r.signal);
          return target.calculate(r);
        };
      const v = Reflect.get(target, key, target) as unknown;
      return typeof v === 'function' ? v.bind(target) : v;
    },
  });
  const f = fixture();
  const access = attachWorkbookEdits(f.authority, supervisor);
  const token = f.grant(f.a, {
    operations: ['workbook.read', 'workbook.edit', 'workbook.calculate'],
  });
  const open = async () => {
    const reply = await host.settle(
      access.open({
        token,
        tenant: f.a.tenant,
        document: f.a.document,
        principal: 'user-1',
        upload: input(bytes),
      })
    );
    if (!reply.ok) throw Error('open');
    return reply.value.handle;
  };
  const release = () => {
    hold = false;
    for (const w of host.exec.workers) w.pair.hold('a', false);
  };
  try {
    let handle = await open();
    if (mode === 'reopen') {
      await host.settle(access.close(handle));
      handle = await open();
      if (
        sessions.length !== 2 ||
        !sessions[0]!.aborted ||
        count(sessions[0]!) !== 0 ||
        sessions[0] === sessions[1]
      )
        return 'stale-session';
    }
    const session = sessions.at(-1)!;
    const ctl = new AbortController();
    if (mode === 'before') ctl.abort();
    const pending = access.calculate(handle, token, { ...request, signal: ctl.signal });
    const settled = settledOf(pending);
    await host.advance(250);
    const participant = participants[0];
    const held = [count(session), count(ctl.signal), participant ? count(participant) : 0];
    let closing: Promise<unknown> | undefined;
    if (!omitStop) {
      if (mode === 'close') closing = access.close(handle);
      if (mode === 'abort' || mode === 'reopen') ctl.abort();
    }
    const stopped = !!participant?.aborted;
    if (participant && stopped && count(participant)) return 'participant-still-waiting';
    if (host.supervisor.counters().admission.cancels.client !== Number(stopped))
      return 'unexpected-cancellations';
    if (stopped) {
      // The participant leaves even when the worker still holds its reply.
      await host.advance(50);
      if (settled.state.kind !== 'value') return 'participant-not-settled';
    }
    release();
    const result = await host.settle(pending);
    if (closing) await host.settle(closing);
    if (mode === 'dispose') await host.settle(access.dispose());
    ctl.abort();
    const left = count(session) + count(ctl.signal) + (participant ? count(participant) : 0);
    return code([
      ['runs', runs],
      ['calls', participants.length],
      ['on', held.join('')],
      ['stop', stopped ? 'y' : 'n'],
      ['reply', result.ok ? 'ok' : result.failure],
      ['left', left],
      ['final', participant?.aborted ? 'y' : 'n'],
    ]);
  } finally {
    release();
    await host.settle(access.dispose());
    const report = await host.settle(host.supervisor.close());
    if (report.heldSlots !== 0 || f.authority.counters().activeDecisions !== 0) throw Error('held');
  }
}

const cases = [
  ['close', 'active', 'runs-1.calls-1.on-111.stop-y.reply-session-closed.left-0.final-y'],
  ['abort', 'active', 'runs-1.calls-1.on-111.stop-y.reply-cancelled.left-0.final-y'],
  ['late', 'inactive', 'runs-1.calls-1.on-111.stop-n.reply-ok.left-0.final-n'],
  ['reopen', 'reopened', 'runs-1.calls-1.on-111.stop-y.reply-cancelled.left-0.final-y'],
  ['dispose', 'disposed', 'runs-1.calls-1.on-111.stop-n.reply-ok.left-0.final-n'],
  ['before', 'inactive', 'runs-0.calls-0.on-000.stop-n.reply-cancelled.left-0.final-n'],
] as const;

export async function signalChecks(): Promise<Observation[]> {
  const out: Observation[] = [];
  for (const [mode, state, expected] of cases) {
    const observation = await runCase({
      id: SESSION,
      check: 'workbook-read.calculate.' + mode,
      adapter: 'server',
      state,
      role: mode === 'before' ? 'control' : 'positive',
      input: { mode, bytes, request, harness: loadedSignalDigest },
      expected,
      run: () => observe(mode),
    });
    for (const id of [SESSION, HOST, JOIN]) out.push({ ...observation, id });
  }
  return out;
}

// Omit each stop at the test boundary. The held run must now finish normally.
export async function signalFaults() {
  const out = [];
  for (const mode of ['close', 'abort'] as const) {
    const actual = await runCase({
      id: mode === 'close' ? SESSION : HOST,
      check: 'workbook-read.calculate.fault-' + mode,
      adapter: 'server',
      state: 'active',
      role: 'control',
      input: { mode, omitStop: true },
      expected: cases[2][2],
      run: () => observe(mode, true),
    });
    out.push({ control: 'skip-calculation-' + mode, detected: actual.expected === actual.actual });
  }
  return out;
}
