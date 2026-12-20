/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Unit controls of the isolation building blocks (server-workbook-calculation, task 1.3).
import { describe, expect, test } from 'bun:test';
import { chmod, mkdtemp, readFile, rm, symlink, writeFile as put } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { createNodeCgroupFs } from '../node-host';
import {
  limitsMatch,
  parseCpuMax,
  parseFlatKeyed,
  parseMaxValue,
  parseProcCgroup,
} from '../cgroup';
import { isSafePath } from '../config';
import { containerCreateArguments, workerNodeArguments } from '../container-plan';
import {
  LineDecoder,
  formatSupervisorMessage,
  parseSupervisorLine,
  parseWorkerLine,
} from '../control';
import { type GateIo, type PayloadModule, runGate } from '../gate';
import { hostCommand, parseIdList, parseUnitList } from '../host';
import { DESIGN_PROFILE, GIB, MIB, resolveIsolationProfile } from '../limits';
import {
  MAX_MUX_DATA,
  MUX_DATA,
  MUX_END,
  MuxDecoder,
  muxControl,
  muxData,
  muxRecord,
} from '../mux';
import { runNames, sliceRelativePath, workerOrdinal } from '../naming';
import { checkSeccompProfile } from '../seccomp';
import { WatchdogPolicy } from '../watchdog';
import { SECCOMP_PROFILE } from './fake-host';

const enc = (s: string): Uint8Array => new TextEncoder().encode(s);

describe('profile', () => {
  test('the design profile matches design section 6', () => {
    expect(DESIGN_PROFILE.worker.memoryBytes).toBe(GIB);
    expect(DESIGN_PROFILE.worker.cpuQuotaMicros).toBe(100_000);
    expect(DESIGN_PROFILE.worker.pids).toBe(64);
    expect(DESIGN_PROFILE.envelope.parentMemoryBytes).toBe(4 * GIB);
    expect(DESIGN_PROFILE.envelope.workMemoryBytes).toBe(2 * GIB);
    expect(DESIGN_PROFILE.budgets).toMatchObject({
      cpuMicros: 30_000_000,
      elapsedMs: 60_000,
      cancelAckMs: 250,
    });
    expect(DESIGN_PROFILE.maxWorkers).toBe(2);
  });

  test('trusted configuration can lower values only', () => {
    const r = resolveIsolationProfile({
      worker: { memoryBytes: 256 * MIB, heapMiB: 128, scratchBytes: 16 * MIB },
      maxWorkers: 1,
    });
    expect(r.ok && r.value.worker.memoryBytes).toBe(256 * MIB);
    expect(resolveIsolationProfile({ worker: { memoryBytes: 2 * GIB } })).toEqual({
      ok: false,
      reason: 'profile-value-raised',
    });
    expect(resolveIsolationProfile({ maxWorkers: 3 })).toEqual({
      ok: false,
      reason: 'profile-value-raised',
    });
    expect(resolveIsolationProfile({ worker: { pids: 1 } })).toEqual({
      ok: false,
      reason: 'profile-value-invalid',
    });
    expect(resolveIsolationProfile({ worker: { pids: 1.5 } })).toEqual({
      ok: false,
      reason: 'profile-value-invalid',
    });
    expect(resolveIsolationProfile({ worker: { swap: 1 } } as never)).toEqual({
      ok: false,
      reason: 'profile-field-unknown',
    });
    expect(resolveIsolationProfile({ extra: 1 } as never)).toEqual({
      ok: false,
      reason: 'profile-field-unknown',
    });
    // Scratch and heap must fit inside the hard memory limit.
    expect(resolveIsolationProfile({ worker: { memoryBytes: 64 * MIB } })).toEqual({
      ok: false,
      reason: 'profile-value-invalid',
    });
  });
});

describe('names and paths', () => {
  test('only an exact name of the expected resource maps to its issued ordinal', () => {
    for (const namespace of ['abc', 'xyz123', 'abcdefghijklmnop']) {
      const names = runNames(namespace)!;
      for (const worker of [1, 21, 1000000, Number.MAX_SAFE_INTEGER]) {
        const container = '/' + names.container(worker);
        const slice = names.workerSlice(worker);
        expect(workerOrdinal(namespace, 'container', container)).toBe(worker);
        expect(workerOrdinal(namespace, 'slice', slice)).toBe(worker);
        expect(workerOrdinal(namespace, 'slice', container)).toBeNull();
        expect(workerOrdinal(namespace, 'container', slice)).toBeNull();
        expect(workerOrdinal('sibling', 'container', container)).toBeNull();
        expect(workerOrdinal('sibling', 'slice', slice)).toBeNull();
      }
    }
    for (const n of ['', '0', '01', '-1', '+1', '1.2', '1e2', '9007199254740992', '1/', '17\n']) {
      expect(workerOrdinal('abc', 'container', '/abc-w' + n)).toBeNull();
      expect(workerOrdinal('abc', 'slice', 'abc-work-w' + n + '.slice')).toBeNull();
    }
    expect(workerOrdinal('abc', 'slice', 'abc-work-w1xslice')).toBeNull();
    expect(workerOrdinal('ab.', 'container', '/abc-w1')).toBeNull();
  });

  test('a namespace has no dash, dot or capital letter', () => {
    for (const bad of ['a', 'ab', 'a-b', 'a.b', 'Abc', '1abc', 'abcdefghijklmnopq', ''])
      expect(runNames(bad)).toBeNull();
    const n = runNames('xlsxr1');
    expect(n?.workerSlice(3)).toBe('xlsxr1-work-w3.slice');
    expect(n?.container(3)).toBe('xlsxr1-w3');
    expect(() => n?.workerSlice(0)).toThrow(RangeError);
    expect(sliceRelativePath('ns-work-w2.slice')).toBe('ns.slice/ns-work.slice/ns-work-w2.slice');
  });

  test('safe paths refuse separators of tool options and traversal', () => {
    expect(isSafePath('/home/u/.state/x@1.service')).toBe(true);
    for (const bad of [
      'rel/path',
      '/a,b',
      '/a:b',
      '/a=b',
      '/a b',
      '/a/../b',
      '/a/./b',
      '/a//b',
      '/a\nb',
      '/',
    ]) {
      expect(isSafePath(bad)).toBe(false);
    }
  });
});

describe('cgroup parsers', () => {
  test('strict values', () => {
    expect(parseMaxValue('1073741824\n')).toBe(1073741824);
    expect(parseMaxValue('max')).toBe('max');
    for (const bad of ['', '-1', '1e9', '0x10', '1 2', '99999999999999999'])
      expect(parseMaxValue(bad)).toBeNull();
    expect(parseCpuMax('100000 100000\n')).toEqual({ quota: 100000, period: 100000 });
    expect(parseCpuMax('max 100000')).toEqual({ quota: 'max', period: 100000 });
    expect(parseCpuMax('100000')).toBeNull();
    expect(parseProcCgroup('0::/a/b.scope\n')).toBe('/a/b.scope');
    expect(parseProcCgroup('0::/a/../b\n')).toBeNull();
    expect(parseProcCgroup('1:name=x:/a\n0::/a\n')).toBeNull();
  });

  test('flat keyed files require the listed keys and refuse malformed lines', () => {
    expect(parseFlatKeyed('max 1\noom 2\noom_kill 3\n', ['oom_kill'] as const)).toEqual({
      oom_kill: 3,
    } as never);
    expect(parseFlatKeyed('max 1\n', ['oom_kill'] as const)).toBeNull();
    const cpuStat =
      'usage_usec 5\nuser_usec 4\nsystem_usec 1\nnice_usec 0\ncore_sched.force_idle_usec 0\nnr_periods 0\nnr_throttled 0\nthrottled_usec 0\nnr_bursts 0\nburst_usec 0\n';
    expect(parseFlatKeyed(cpuStat, ['usage_usec'] as const)).toEqual({ usage_usec: 5 } as never);
    expect(parseFlatKeyed('oom_kill x\n', ['oom_kill'] as const)).toBeNull();
    expect(parseFlatKeyed('oom_kill 1 2\n', ['oom_kill'] as const)).toBeNull();
  });

  test('limits must match exactly', () => {
    const exact = {
      memoryMax: GIB,
      swapMax: 0,
      cpuMax: { quota: 100000, period: 100000 },
      pidsMax: 64,
    } as const;
    const want = { memoryBytes: GIB, swapBytes: 0, cpuQuotaMicros: 100000, pids: 64 };
    expect(limitsMatch(exact, want)).toBe(true);
    expect(limitsMatch({ ...exact, memoryMax: GIB - 1 }, want)).toBe(false);
    expect(limitsMatch({ ...exact, swapMax: 'max' }, want)).toBe(false);
    expect(limitsMatch({ ...exact, cpuMax: { quota: 'max', period: 100000 } }, want)).toBe(false);
    expect(limitsMatch({ ...exact, pidsMax: null }, want)).toBe(false);
  });
});

describe('control lines and records', () => {
  test('lines round-trip and refuse anything else', () => {
    expect(
      parseSupervisorLine(
        formatSupervisorMessage({ kind: 'release', job: 12, attempt: 3, mode: 5 }).trim()
      )
    ).toEqual({
      kind: 'release',
      job: 12,
      attempt: 3,
      mode: 5,
    });
    for (const bad of ['G0:1:0', 'G1:1:16', 'G1:1:01', 'G1:1', 'G99999999999999999:1:0', 'X', '']) {
      expect(parseSupervisorLine(bad)).toBeNull();
    }
    expect(parseWorkerLine('D0:100000')).toEqual({ kind: 'done', status: 0, value: 100000 });
    for (const bad of ['D3:0', 'D0:-1', 'D0:01', 'P2', 'R2', 'hello'])
      expect(parseWorkerLine(bad)).toBeNull();
  });

  test('the line decoder stops at the caps', () => {
    const d = new LineDecoder(parseWorkerLine, 64, 100);
    expect(d.push(enc('R1\n'))).toHaveLength(1);
    expect(d.push(enc('x'.repeat(70)))).toEqual([]);
    expect(d.violation).toBe('line-too-long');
    const e = new LineDecoder(parseWorkerLine, 64, 10);
    e.push(enc('R1\nR1\nR1\nR1\n'));
    expect(e.violation).toBe('output-too-large');
    const f = new LineDecoder(parseWorkerLine);
    f.push(new Uint8Array([0x52, 0x00, 0x0a]));
    expect(f.violation).toBe('byte-not-allowed');
  });

  test('records decode across any split and pass data without buffering', () => {
    const lines: string[] = [];
    const data: number[] = [];
    let ends = 0;
    const d = new MuxDecoder(
      {
        control: (l) => (lines.push(l), true),
        data: (f) => (data.push(...f), true),
        end: () => (ends++, true),
      },
      100
    );
    const big = new Uint8Array(MAX_MUX_DATA + 10).fill(7);
    const stream = new Uint8Array([
      ...muxControl('P4'),
      ...muxData(big).flatMap((r) => [...r]),
      ...muxRecord(MUX_END),
      ...muxControl('D0:1'),
    ]);
    for (let i = 0; i < stream.length; i += 997) d.push(stream.subarray(i, i + 997));
    expect(d.violation).toBeNull();
    expect(lines).toEqual(['P4', 'D0:1']);
    expect(data.length).toBe(big.length);
    expect(ends).toBe(1);
  });

  test('record negative controls', () => {
    const sink = { control: () => true, data: () => true, end: () => true };
    const cases: [Uint8Array, string][] = [
      [new Uint8Array([9, 0, 0, 0, 0]), 'record-unknown'],
      [muxRecord(MUX_DATA, new Uint8Array(0)), 'record-too-large'],
      [new Uint8Array([MUX_DATA, 0, 1, 0, 1]), 'record-too-large'],
      [new Uint8Array([1, 0, 0, 0, 64]), 'record-too-large'],
      [new Uint8Array([MUX_END, 0, 0, 0, 1]), 'record-too-large'],
      [
        new Uint8Array([...muxRecord(MUX_END), ...muxRecord(MUX_DATA, new Uint8Array(1))]),
        'record-after-end',
      ],
      [new Uint8Array([1, 0, 0, 0, 1, 0x80]), 'control-not-ascii'],
    ];
    for (const [bytes, violation] of cases) {
      const d = new MuxDecoder(sink, 100);
      d.push(bytes);
      expect(d.violation).toBe(violation as never);
    }
    const capped = new MuxDecoder(sink, 4);
    capped.push(new Uint8Array([...muxControl('P4'), ...muxControl('P4'), ...muxControl('P4')]));
    expect(capped.violation).toBe('control-output-too-large');
  });
});

describe('system call profile compatibility', () => {
  const withRule = (rule: object): object => ({
    ...SECCOMP_PROFILE,
    syscalls: [...SECCOMP_PROFILE.syscalls, rule],
  });
  test('accepts the test profile', () => {
    expect(checkSeccompProfile(SECCOMP_PROFILE, 'x64')).toBeNull();
  });
  test('refuses each weakened variant', () => {
    expect(
      checkSeccompProfile({ ...SECCOMP_PROFILE, defaultAction: 'SCMP_ACT_ALLOW' }, 'x64')
    ).toBe('default-allows');
    expect(
      checkSeccompProfile(withRule({ names: ['vfork'], action: 'SCMP_ACT_ALLOW' }), 'x64')
    ).toBe('process-creation-allowed');
    expect(
      checkSeccompProfile(withRule({ names: ['clone3'], action: 'SCMP_ACT_ALLOW' }), 'x64')
    ).toBe('clone3-allowed');
    expect(
      checkSeccompProfile(withRule({ names: ['clone'], action: 'SCMP_ACT_ALLOW' }), 'x64')
    ).toBe('clone-unconditional');
    expect(
      checkSeccompProfile(
        withRule({
          names: ['clone'],
          action: 'SCMP_ACT_ALLOW',
          args: [{ index: 0, op: 'SCMP_CMP_MASKED_EQ', value: 0x10000, valueTwo: 0x10000 }],
        }),
        'x64'
      )
    ).toBe('clone-namespaces');
    expect(checkSeccompProfile(withRule({ names: ['x'], action: 'SCMP_ACT_NOTIFY' }), 'x64')).toBe(
      'notify-action'
    );
    expect(checkSeccompProfile({ defaultAction: 'SCMP_ACT_ERRNO', syscalls: [] }, 'x64')).toBe(
      'profile-shape'
    );
  });
  test('ignores rules that need a capability or another architecture', () => {
    expect(
      checkSeccompProfile(
        withRule({
          names: ['fork'],
          action: 'SCMP_ACT_ALLOW',
          includes: { caps: ['CAP_SYS_ADMIN'] },
        }),
        'x64'
      )
    ).toBeNull();
    expect(
      checkSeccompProfile(
        withRule({ names: ['fork'], action: 'SCMP_ACT_ALLOW', includes: { arches: ['s390x'] } }),
        'x64'
      )
    ).toBeNull();
    expect(
      checkSeccompProfile(
        withRule({ names: ['fork'], action: 'SCMP_ACT_ALLOW', includes: { arches: ['amd64'] } }),
        'x64'
      )
    ).toBe('process-creation-allowed');
  });
});

describe('host commands', () => {
  const plan = {
    name: 'tst-w1',
    namespace: 'tst',
    worker: 1,
    imageId: `sha256:${'b'.repeat(64)}`,
    workerSlice: 'tst-work-w1.slice',
    bundleDir: '/state/tst/bundle',
    seccompPath: '/state/tst/seccomp.json',
    limits: DESIGN_PROFILE.worker,
  };
  test('the create arguments hold every isolation flag', () => {
    const a = containerCreateArguments(plan).join(' ');
    for (const flag of [
      '--pull never',
      '--network none',
      '--read-only',
      '--cap-drop ALL',
      '--security-opt no-new-privileges',
      '--security-opt seccomp=/state/tst/seccomp.json',
      '--user 65534:65534',
      '--ipc none',
      '--cgroupns private',
      '--memory 1073741824',
      '--memory-swap 1073741824',
      '--cpus 1',
      '--pids-limit 64',
      '--cgroup-parent tst-work-w1.slice',
      'type=bind,src=/state/tst/bundle,dst=/payload,readonly',
    ]) {
      expect(a).toContain(flag);
    }
    expect(workerNodeArguments(DESIGN_PROFILE.worker)).toContain('--permission');
  });
  test('every value is checked before it enters an argument', () => {
    expect(() => hostCommand({ kind: 'inspect', containerId: 'abc; rm -rf /' })).toThrow(
      RangeError
    );
    expect(() => hostCommand({ kind: 'stop-unit', unit: 'other.service' })).toThrow(RangeError);
    expect(() => hostCommand({ kind: 'stop-unit', unit: '--all' })).toThrow(RangeError);
    expect(() => hostCommand({ kind: 'list-units', patterns: ['*'] })).toThrow(RangeError);
    expect(() =>
      hostCommand({
        kind: 'start-slice',
        unit: 'tst-sup.scope',
        limits: { memoryBytes: 1, cpuQuotaMicros: 1, tasks: 1 },
      })
    ).toThrow(RangeError);
    expect(() =>
      hostCommand({
        kind: 'start-slice',
        unit: 'tst-work-w1.slice',
        limits: { memoryBytes: -1, cpuQuotaMicros: 1, tasks: 1 },
      })
    ).toThrow(RangeError);
    const s = hostCommand({
      kind: 'start-slice',
      unit: 'tst-work-w1.slice',
      limits: { memoryBytes: GIB, cpuQuotaMicros: 100000, tasks: 64 },
    });
    expect(s.args).toContain('CPUQuotaPerSecUSec');
    expect(s.args[s.args.indexOf('CPUQuotaPerSecUSec') + 2]).toBe('1000000');
    expect(parseIdList(`${'a'.repeat(64)}\nnot-an-id\n`)).toBeNull();
    expect(parseUnitList('tst-work-w1.slice loaded active\nevil;unit loaded\n')).toBeNull();
  });
});

describe('watchdog policy', () => {
  const budgets = { ...DESIGN_PROFILE.budgets, cpuMicros: 1000, elapsedMs: 100, cancelAckMs: 10 };
  test('each budget decides from supervisor readings only', () => {
    const w = new WatchdogPolicy(budgets, 0);
    expect(w.sample(999, 50)).toBeNull();
    expect(w.sample(1000, 50)).toBe('cpu-budget');
    expect(new WatchdogPolicy(budgets, 0).sample(0, 100)).toBe('elapsed-budget');
    const c = new WatchdogPolicy(budgets, 0);
    c.cancelRequested(20);
    expect(c.sample(0, 29)).toBeNull();
    expect(c.sample(0, 30)).toBe('cancel-timeout');
    const a = new WatchdogPolicy(budgets, 0);
    a.cancelRequested(20);
    a.cancelAcknowledged();
    expect(a.sample(0, 50)).toBeNull();
    const m = new WatchdogPolicy(budgets, 0);
    expect(m.sample(null, 1)).toBeNull();
    expect(m.sample(null, 2)).toBeNull();
    expect(m.sample(null, 3)).toBe('observation-lost');
  });
});

describe('the worker gate', () => {
  function gate(payload?: PayloadModule) {
    const out: Uint8Array[] = [];
    const exits: number[] = [];
    let loaded = 0;
    let input: (c: Uint8Array) => void = () => undefined;
    let inputEnd: () => void = () => undefined;
    const timers: (() => void)[] = [];
    const io: GateIo = {
      write: (b, done) => (out.push(b.slice()), done?.(), true),
      onDrain: () => undefined,
      onInput: (l) => (input = l),
      onInputEnd: (l) => (inputEnd = l),
      pauseInput: () => undefined,
      exit: (code) => exits.push(code),
      setTimer: (_ms, fn) => (
        timers.push(fn),
        { cancel: () => timers.splice(timers.indexOf(fn), 1) }
      ),
      load: async () => (loaded++, payload ?? { run: async () => 5 }),
    };
    runGate(io);
    return {
      out,
      exits,
      input: (s: string | Uint8Array) => input(typeof s === 'string' ? enc(s) : s),
      inputEnd: () => inputEnd(),
      timers,
      loads: () => loaded,
    };
  }
  const flush = (): Promise<void> => new Promise((r) => setTimeout(r, 5));

  test('announces ready and loads nothing before release', async () => {
    const g = gate();
    expect(new TextDecoder().decode(g.out[0])).toBe('R1\n');
    await flush();
    expect(g.loads()).toBe(0);
    g.input('G1:1:0\n');
    await flush();
    expect(g.loads()).toBe(1);
    expect(g.exits).toEqual([0]);
  });

  test('negative controls before release', async () => {
    for (const bad of [
      'C\n',
      'L\n',
      'G0:1:0\n',
      'hello\n',
      'x'.repeat(80),
      new Uint8Array([0xff, 0x0a]),
    ]) {
      const g = gate();
      g.input(bad);
      await flush();
      expect(g.exits).toEqual([2]);
      expect(g.loads()).toBe(0);
    }
    const ended = gate();
    ended.inputEnd();
    expect(ended.exits).toEqual([4]);
    const timeout = gate();
    timeout.timers[0]();
    expect(timeout.exits).toEqual([3]);
    expect(timeout.loads()).toBe(0);
  });

  test('a second release, a line after release and an unknown record stop the worker', async () => {
    const stall: PayloadModule = { run: () => new Promise(() => undefined) };
    for (const after of [
      'G1:1:0\n',
      'C\nC\nC\n',
      muxRecord(9, new Uint8Array(0)),
      muxControl('G1:1:0'),
    ]) {
      const g = gate(stall);
      g.input('G1:1:0\n');
      await flush();
      g.input(after);
      await flush();
      expect(g.exits).toEqual([2]);
    }
  });

  test('link data before the supervisor opens the link stops the worker', async () => {
    const g = gate({ run: () => new Promise(() => undefined) });
    g.input('G1:1:0\n');
    await flush();
    g.input(muxRecord(MUX_DATA, new Uint8Array([1])));
    await flush();
    expect(g.exits).toEqual([2]);
  });

  test('the release and the first records may share one chunk', async () => {
    const g = gate({
      run: (c) =>
        new Promise((r) =>
          c.signal.aborted ? r(0) : c.signal.addEventListener('abort', () => r(0))
        ),
    });
    g.input(new Uint8Array([...enc('G1:1:0\n'), ...muxControl('C')]));
    await flush();
    expect(g.exits).toEqual([0]);
  });
});

describe('the real cgroup file adapter', () => {
  test('writes a write-only file, as cgroup.kill is', async () => {
    const dir = await mkdtemp(join(tmpdir(), 'isolation-write-'));
    try {
      const file = join(dir, 'cgroup.kill');
      await put(file, '');
      await chmod(file, 0o200);
      const fs = createNodeCgroupFs();
      expect(await fs.write(file, '1')).toBe(true);
      await chmod(file, 0o600);
      expect(await readFile(file, 'utf8')).toBe('1');
      // No create, and no write through a final symbolic link.
      expect(await fs.write(join(dir, 'absent'), '1')).toBe(false);
      await symlink(file, join(dir, 'link'));
      expect(await fs.write(join(dir, 'link'), '1')).toBe(false);
    } finally {
      await rm(dir, { recursive: true, force: true });
    }
  });
});
