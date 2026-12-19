/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Executor controls on a trusted in-memory host (server-workbook-calculation, task 1.3, work
// check `worker.loss`). Each negative control changes one fact and requires a refusal before the
// release line reaches the worker, or the exact attribution after release.
import { describe, expect, test } from 'bun:test';
import type { WorkerOutcome } from '../worker-run';
import {
  COUNT_TARGET,
  TEST_MODE_AWAIT_CANCEL,
  TEST_MODE_COUNT,
  TEST_MODE_IDLE,
} from '../test-payload';
import {
  FakeWorld,
  NS,
  SECCOMP_PROFILE,
  SUP,
  WORK,
  makeExecutor,
  sleep,
  testConfig,
} from './fake-host';

async function opened(world = new FakeWorld(), config = testConfig()) {
  const ex = makeExecutor(world, config);
  const r = await ex.open();
  if (!r.ok) throw new Error(`open refused: ${r.reason}`);
  return { world, ex };
}

async function runOnce(world: FakeWorld, mode = TEST_MODE_IDLE): Promise<WorkerOutcome> {
  const { ex } = await opened(world);
  const launched = ex.launch({ job: 7, attempt: 1, mode });
  if (!launched.ok) throw new Error(launched.reason);
  return launched.value.outcome;
}

describe('a released worker', () => {
  test('completes the idle job, then cleanup releases the slot', async () => {
    const { world, ex } = await opened();
    const r = ex.launch({ job: 1, attempt: 1, mode: TEST_MODE_IDLE });
    expect(r.ok).toBe(true);
    if (!r.ok) return;
    const o = await r.value.outcome;
    expect(o.kind).toBe('exited');
    if (o.kind !== 'exited') return;
    expect(o.attribution).toBe('completed');
    expect(o.result).toBe(0);
    expect(o.record.phase).toBe('finishing');
    expect(o.record.cleanup).toBe('verified');
    expect(o.record.state).toBe('cleaned');
    expect(world.released).toHaveLength(1);
    expect(world.containers.size).toBe(0);
    expect(world.dirs.has(world.sliceDir(1))).toBe(false);
    const s = ex.snapshot();
    expect(s.slotsInUse).toBe(0);
    expect(s.releases).toBe(1);
    expect(s.exits.completed).toBe(1);
    expect(await ex.close()).toBe('clean');
    expect([...world.staged.keys()].filter((k) => k.startsWith('/state'))).toEqual([]);
  });

  test('returns the bounded count of the count job', async () => {
    const o = await runOnce(new FakeWorld(), TEST_MODE_COUNT);
    expect(o.kind === 'exited' && o.attribution).toBe('completed');
    expect(o.kind === 'exited' && o.result).toBe(COUNT_TARGET);
  });

  test('acknowledges a cancellation and reports it', async () => {
    const { ex } = await opened();
    const r = ex.launch({ job: 2, attempt: 3, mode: TEST_MODE_AWAIT_CANCEL });
    if (!r.ok) throw new Error(r.reason);
    for (let i = 0; i < 100 && r.value.record.phase !== 'working'; i++) await sleep(5);
    expect(r.value.cancel()).toBe(true);
    const o = await r.value.outcome;
    expect(o.kind === 'exited' && o.attribution).toBe('cancelled');
    expect(o.record.cancelAckMs).not.toBeNull();
    expect(o.record.attempt).toBe(3);
    expect(ex.snapshot().cancelAcks).toBe(1);
  });

  test('kills a worker that does not acknowledge a cancellation', async () => {
    const world = new FakeWorld();
    world.faults.deafAfterRelease = true;
    const { ex } = await opened(world);
    const r = ex.launch({ job: 2, attempt: 1, mode: TEST_MODE_AWAIT_CANCEL });
    if (!r.ok) throw new Error(r.reason);
    for (let i = 0; i < 100 && r.value.record.phase !== 'working'; i++) await sleep(5);
    r.value.cancel();
    const o = await r.value.outcome;
    expect(o.kind === 'exited' && o.attribution).toBe('cancel-timeout');
    expect(o.record.kill).toBe('cancel-timeout');
    expect(world.kills.length).toBeGreaterThan(0);
  });

  test('kills at the CPU budget from the outside reading', async () => {
    const world = new FakeWorld();
    world.faults.sliceFile = {
      'cpu.stat': 'usage_usec 30000000\nuser_usec 1\nsystem_usec 1\nnr_periods 1\nnr_throttled 0\n',
    };
    const o = await runOnce(world, TEST_MODE_AWAIT_CANCEL);
    expect(o.kind === 'exited' && o.attribution).toBe('cpu-budget');
  });

  test('kills at the elapsed budget', async () => {
    const world = new FakeWorld();
    const { ex } = await opened(
      world,
      testConfig({ budgets: { elapsedMs: 80, cancelAckMs: 60, cleanupMs: 300, launchMs: 2000 } })
    );
    const r = ex.launch({ job: 1, attempt: 1, mode: TEST_MODE_AWAIT_CANCEL });
    if (!r.ok) throw new Error(r.reason);
    const o = await r.value.outcome;
    expect(o.kind === 'exited' && o.attribution).toBe('elapsed-budget');
  });

  test('kills when the CPU reading is lost', async () => {
    const world = new FakeWorld();
    world.faults.sliceFile = { 'cpu.stat': 'garbage\n' };
    const o = await runOnce(world, TEST_MODE_AWAIT_CANCEL);
    expect(o.kind === 'exited' && o.attribution).toBe('observation-lost');
  });

  test('attributes memory exhaustion only with an oom_kill increase', async () => {
    const world = new FakeWorld();
    world.faults.sliceFile = { 'memory.events': 'max 3\noom 1\noom_kill 1\n' };
    const { ex } = await opened(world);
    const r = ex.launch({ job: 1, attempt: 1, mode: TEST_MODE_AWAIT_CANCEL });
    if (!r.ok) throw new Error(r.reason);
    for (let i = 0; i < 100 && r.value.record.phase !== 'working'; i++) await sleep(5);
    [...world.containers.values()][0].kill?.();
    const o = await r.value.outcome;
    expect(o.kind === 'exited' && o.attribution).toBe('memory-limit');
    expect(o.record.oomKills).toBe(1);
  });

  test('negative control: a lost worker without oom_kill is not called memory exhaustion', async () => {
    const world = new FakeWorld();
    world.faults.inspect = (d) => {
      (d.State as Record<string, unknown>).OOMKilled = true;
    };
    const { ex } = await opened(world);
    const r = ex.launch({ job: 1, attempt: 1, mode: TEST_MODE_AWAIT_CANCEL });
    if (!r.ok) throw new Error(r.reason);
    for (let i = 0; i < 100 && r.value.record.phase !== 'working'; i++) await sleep(5);
    [...world.containers.values()][0].kill?.();
    const o = await r.value.outcome;
    expect(o.kind === 'exited' && o.attribution).toBe('worker-lost');
    expect(o.record.phase).toBe('working');
  });

  test('a stdout flood is a protocol violation', async () => {
    const world = new FakeWorld();
    world.faults.stdoutAfterRelease = 'X'.repeat(200);
    const o = await runOnce(world, TEST_MODE_AWAIT_CANCEL);
    expect(o.kind === 'exited' && o.attribution).toBe('protocol-violation');
  });

  test('error output is counted and discarded', async () => {
    const world = new FakeWorld();
    world.faults.stderrBytes = 5000;
    const { ex } = await opened(world);
    const r = ex.launch({ job: 1, attempt: 1, mode: TEST_MODE_COUNT });
    if (!r.ok) throw new Error(r.reason);
    const o = await r.value.outcome;
    expect(o.record.stderrBytes).toBe(5000);
    expect(ex.snapshot().stderrBytesDiscarded).toBe(5000);
  });

  test('a stuck attach client is stopped after a kill, within the cleanup bound', async () => {
    const world = new FakeWorld();
    world.faults.clientStuck = true;
    world.faults.sliceFile = {
      'cpu.stat': 'usage_usec 30000000\nuser_usec 1\nsystem_usec 1\nnr_periods 1\nnr_throttled 0\n',
    };
    const o = await runOnce(world, TEST_MODE_AWAIT_CANCEL);
    expect(o.kind === 'exited' && o.attribution).toBe('cpu-budget');
    expect(o.record.cleanup).toBe('verified');
  });

  test('user close stops a running worker and cleans up', async () => {
    const { world, ex } = await opened();
    const r = ex.launch({ job: 1, attempt: 1, mode: TEST_MODE_AWAIT_CANCEL });
    if (!r.ok) throw new Error(r.reason);
    for (let i = 0; i < 100 && r.value.record.phase !== 'working'; i++) await sleep(5);
    const o = await r.value.close();
    expect(o.kind === 'exited' && o.attribution).toBe('closed');
    expect(world.containers.size).toBe(0);
  });
});

describe('the release barrier refuses before release', () => {
  const refusals: [string, (w: FakeWorld) => void, string][] = [
    [
      'scope memory limit',
      (w) => (w.faults.scopeFile = { 'memory.max': 'max\n' }),
      'effective-limits-mismatch',
    ],
    [
      'scope swap limit',
      (w) => (w.faults.scopeFile = { 'memory.swap.max': '1048576\n' }),
      'effective-limits-mismatch',
    ],
    [
      'scope CPU quota',
      (w) => (w.faults.scopeFile = { 'cpu.max': 'max 100000\n' }),
      'effective-limits-mismatch',
    ],
    [
      'scope pids limit',
      (w) => (w.faults.scopeFile = { 'pids.max': '65\n' }),
      'effective-limits-mismatch',
    ],
    [
      'slice memory limit',
      (w) => (w.faults.sliceFile = { 'memory.max': '2147483648\n' }),
      'effective-limits-mismatch',
    ],
    [
      'work slice CPU changed after open',
      (w) => (w.faults.inspect = () => w.files.set(`${WORK}/cpu.max`, '300000 100000\n')),
      'effective-limits-mismatch',
    ],
    [
      'process outside the group',
      (w) => (w.faults.procCgroup = '0::/user.slice/elsewhere.scope\n'),
      'group-mismatch',
    ],
    ['oom group not set', (w) => (w.faults.oomGroupWrite = false), 'oom-group-unset'],
    ['output before ready', (w) => (w.faults.preamble = 'hello\n'), 'gate-not-ready'],
    ['create failure', (w) => (w.faults.createFails = true), 'create-failed'],
    [
      'network',
      (w) =>
        (w.faults.inspect = (d) =>
          ((d.HostConfig as Record<string, unknown>).NetworkMode = 'bridge')),
      'launch-config-mismatch',
    ],
    [
      'writable root',
      (w) =>
        (w.faults.inspect = (d) =>
          ((d.HostConfig as Record<string, unknown>).ReadonlyRootfs = false)),
      'launch-config-mismatch',
    ],
    [
      'capability',
      (w) =>
        (w.faults.inspect = (d) =>
          ((d.HostConfig as Record<string, unknown>).CapAdd = ['NET_RAW'])),
      'launch-config-mismatch',
    ],
    [
      'privileged',
      (w) =>
        (w.faults.inspect = (d) => ((d.HostConfig as Record<string, unknown>).Privileged = true)),
      'launch-config-mismatch',
    ],
    [
      'swap allowed',
      (w) =>
        (w.faults.inspect = (d) => ((d.HostConfig as Record<string, unknown>).MemorySwap = -1)),
      'launch-config-mismatch',
    ],
    [
      'other profile',
      (w) =>
        (w.faults.inspect = (d) =>
          ((d.HostConfig as Record<string, unknown>).SecurityOpt = [
            'no-new-privileges',
            'seccomp=unconfined',
          ])),
      'launch-config-mismatch',
    ],
    [
      'writable bundle',
      (w) => (w.faults.inspect = (d) => ((d.Mounts as Record<string, unknown>[])[0].RW = true)),
      'launch-config-mismatch',
    ],
    [
      'extra mount',
      (w) =>
        (w.faults.inspect = (d) =>
          (d.Mounts as unknown[]).push({
            Type: 'bind',
            Source: '/',
            Destination: '/host',
            RW: false,
          })),
      'launch-config-mismatch',
    ],
    [
      'secret in environment',
      (w) =>
        (w.faults.inspect = (d) => (d.Config as Record<string, unknown[]>).Env.push('TOKEN=x')),
      'launch-config-mismatch',
    ],
    [
      'host process namespace',
      (w) =>
        (w.faults.inspect = (d) => ((d.HostConfig as Record<string, unknown>).PidMode = 'host')),
      'launch-config-mismatch',
    ],
    [
      'device',
      (w) =>
        (w.faults.inspect = (d) =>
          ((d.HostConfig as Record<string, unknown>).Devices = [{ PathOnHost: '/dev/kmsg' }])),
      'launch-config-mismatch',
    ],
  ];
  for (const [name, fault, reason] of refusals) {
    test(name, async () => {
      const world = new FakeWorld();
      fault(world);
      const o = await runOnce(world, TEST_MODE_IDLE);
      expect(o.kind).toBe('refused');
      expect(o.kind === 'refused' && o.reason).toBe(reason as never);
      expect(world.released).toEqual([]);
      expect(o.record.cleanup).toBe('verified');
      expect(world.containers.size).toBe(0);
      expect(world.dirs.has(world.sliceDir(1))).toBe(false);
    });
  }

  test('a launch timeout during create leaks nothing', async () => {
    const world = new FakeWorld();
    const config = testConfig({
      budgets: { launchMs: 100, cleanupMs: 300, cancelAckMs: 60, elapsedMs: 2000 },
    });
    const ex = makeExecutor(world, config);
    expect((await ex.open()).ok).toBe(true);
    const host = world.host();
    const slow = {
      ...host,
      run: async (op: Parameters<typeof host.run>[0]) => {
        if (op.kind === 'create') await sleep(200);
        return host.run(op);
      },
    };
    const ex2 = new (ex.constructor as typeof import('../executor').LinuxExecutor)(config, {
      host: slow,
      cgroupFs: world.cgroupFs(),
      files: world.staging(),
      clock: { now: () => performance.now() },
      scheduler: {
        after: (ms, fn) => {
          const t = setTimeout(fn, ms);
          return { cancel: () => clearTimeout(t) };
        },
      },
      arch: 'x64',
    });
    expect((await ex2.open()).ok).toBe(true);
    const r = ex2.launch({ job: 1, attempt: 1, mode: 0 });
    if (!r.ok) throw new Error(r.reason);
    const o = await r.value.outcome;
    expect(o.kind === 'refused' && o.reason).toBe('launch-timeout');
    expect(world.containers.size).toBe(0);
    expect(world.released).toEqual([]);
  });
});

describe('the executor', () => {
  test('refuses before open and after close', async () => {
    const world = new FakeWorld();
    const ex = makeExecutor(world);
    expect(ex.launch({ job: 1, attempt: 1, mode: 0 })).toEqual({
      ok: false,
      reason: 'isolation-unverified',
    });
    expect((await ex.open()).ok).toBe(true);
    await ex.close();
    expect(ex.launch({ job: 1, attempt: 1, mode: 0 })).toEqual({
      ok: false,
      reason: 'executor-closed',
    });
  });

  test('refuses invalid jobs', async () => {
    const { ex } = await opened();
    for (const job of [
      { job: 0, attempt: 1, mode: 0 },
      { job: 1, attempt: -1, mode: 0 },
      { job: 1.5, attempt: 1, mode: 0 },
      { job: 1, attempt: 1, mode: 16 },
      { job: Number.MAX_SAFE_INTEGER + 1, attempt: 1, mode: 0 },
    ]) {
      expect(ex.launch(job)).toEqual({ ok: false, reason: 'job-invalid' });
    }
  });

  test('holds at most two workers', async () => {
    const { world, ex } = await opened();
    const a = ex.launch({ job: 1, attempt: 1, mode: TEST_MODE_AWAIT_CANCEL });
    const b = ex.launch({ job: 2, attempt: 1, mode: TEST_MODE_AWAIT_CANCEL });
    expect(a.ok && b.ok).toBe(true);
    expect(ex.launch({ job: 3, attempt: 1, mode: 0 })).toEqual({
      ok: false,
      reason: 'worker-slots-full',
    });
    for (let i = 0; i < 200 && world.released.length < 2; i++) await sleep(5);
    expect(world.hostCalls.filter((c) => c === 'create')).toHaveLength(2);
    if (!a.ok || !b.ok) return;
    await a.value.close();
    const c = ex.launch({ job: 3, attempt: 1, mode: 0 });
    expect(c.ok).toBe(true);
    await b.value.close();
    if (c.ok) await c.value.outcome;
    expect(ex.snapshot().slotsPeak).toBe(2);
  });

  test('maxWorkers can be lowered to one', async () => {
    const { ex } = await opened(
      new FakeWorld(),
      testConfig({ maxWorkers: 1, budgets: { cleanupMs: 300 } })
    );
    const a = ex.launch({ job: 1, attempt: 1, mode: TEST_MODE_AWAIT_CANCEL });
    expect(ex.launch({ job: 2, attempt: 1, mode: 0 })).toEqual({
      ok: false,
      reason: 'worker-slots-full',
    });
    if (a.ok) await a.value.close();
  });

  test('quarantines a slot until a reap verifies cleanup', async () => {
    const world = new FakeWorld();
    world.faults.sliceStays = true;
    const { ex } = await opened(world, testConfig({ maxWorkers: 1, budgets: { cleanupMs: 100 } }));
    const r = ex.launch({ job: 1, attempt: 1, mode: TEST_MODE_IDLE });
    if (!r.ok) throw new Error(r.reason);
    const o = await r.value.outcome;
    expect(o.record.cleanup).toBe('group-remains');
    expect(o.record.state).toBe('quarantined');
    expect(ex.launch({ job: 2, attempt: 1, mode: 0 })).toEqual({
      ok: false,
      reason: 'worker-slots-full',
    });
    expect(await ex.reap()).toBe('leftovers');
    world.faults.sliceStays = false;
    expect(await ex.reap()).toBe('clean');
    expect(ex.launch({ job: 2, attempt: 1, mode: 0 }).ok).toBe(true);
  });

  test('the reaper leaves containers of other owners alone', async () => {
    const world = new FakeWorld();
    world.foreign.push({
      id: 'c'.repeat(64),
      name: 'other-w1',
      labels: { 'dev.xlsx-editor.isolation.namespace': NS },
    });
    const ex = makeExecutor(world);
    expect(await ex.open()).toEqual({ ok: false, reason: 'namespace-in-use' });
    expect(world.foreign).toHaveLength(1);
  });

  test('the startup reaper removes leftovers of its own namespace', async () => {
    const world = new FakeWorld();
    world.foreign.push({
      id: 'd'.repeat(64),
      name: `${NS}-w4`,
      labels: {
        'dev.xlsx-editor.isolation.namespace': NS,
        'dev.xlsx-editor.isolation.worker': '4',
      },
    });
    world.group(world.sliceDir(4), 1, '1 100000', 1);
    const ex = makeExecutor(world);
    const r = await ex.open();
    expect(r.ok && r.value.reaped).toBe('clean');
    expect(world.foreign).toHaveLength(0);
    expect(world.dirs.has(world.sliceDir(4))).toBe(false);
  });

  test('a snapshot holds no identifier, path or worker output', async () => {
    const world = new FakeWorld();
    world.faults.stderrBytes = 64;
    const o = await runOnce(world, TEST_MODE_COUNT);
    const text = JSON.stringify(o.record);
    for (const secret of ['/sys', '/state', '/pin', 'aaaa', NS, 'docker', 'scope'])
      expect(text).not.toContain(secret);
  });
});

describe('open refuses an unverified host', () => {
  const cases: [string, (w: FakeWorld) => void, string, Parameters<typeof testConfig>[1]?][] = [
    [
      'no cgroup v2',
      (w) => w.dirs.delete('/sys/fs/cgroup/cgroup.controllers'),
      'cgroup-unavailable',
    ],
    [
      'memory not delegated',
      (w) =>
        w.files.set(`${w.sliceDir(0).split('/tst.slice')[0]}/cgroup.subtree_control`, 'cpu pids\n'),
      'controllers-missing',
    ],
    [
      'parent memory raised',
      (w) => w.files.set(`${WORK.split('/tst-work.slice')[0]}/memory.max`, 'max\n'),
      'envelope-mismatch',
    ],
    [
      'work swap allowed',
      (w) => w.files.set(`${WORK}/memory.swap.max`, 'max\n'),
      'envelope-mismatch',
    ],
    [
      'supervisor inside work',
      (w) => (w.supervisorGroup = `${WORK.slice('/sys/fs/cgroup'.length)}/x.scope`),
      'supervisor-not-separate',
    ],
    [
      'supervisor outside envelope',
      (w) => (w.supervisorGroup = '/user.slice/other.scope'),
      'supervisor-not-separate',
    ],
    [
      'supervisor without limit',
      (w) => w.files.set(`${SUP}/memory.max`, 'max\n'),
      'supervisor-not-separate',
    ],
    [
      'runtime not rootless',
      (w) =>
        (w.faults.runtimeInfo = (i) =>
          (i.SecurityOptions = ['name=seccomp,profile=builtin', 'name=cgroupns'])),
      'environment-unavailable',
    ],
    [
      'runtime on cgroup v1',
      (w) => (w.faults.runtimeInfo = (i) => (i.CgroupVersion = '1')),
      'environment-unavailable',
    ],
    [
      'image as root',
      (w) => (w.faults.image = (i) => ((i.Config as Record<string, unknown>).User = '')),
      'image-mismatch',
    ],
    [
      'image with volume',
      (w) =>
        (w.faults.image = (i) => ((i.Config as Record<string, unknown>).Volumes = { '/data': {} })),
      'image-mismatch',
    ],
    [
      'other image',
      (w) => (w.faults.image = (i) => (i.Id = `sha256:${'e'.repeat(64)}`)),
      'image-mismatch',
    ],
  ];
  for (const [name, fault, reason] of cases) {
    test(name, async () => {
      const world = new FakeWorld();
      fault(world);
      const ex = makeExecutor(world);
      expect(await ex.open()).toEqual({ ok: false, reason: reason as never });
      expect(ex.launch({ job: 1, attempt: 1, mode: 0 })).toEqual({
        ok: false,
        reason: 'isolation-unverified',
      });
      expect(world.hostCalls).not.toContain('create');
    });
  }

  test('a profile that allows fork', async () => {
    const forkProfile = JSON.stringify({
      ...SECCOMP_PROFILE,
      syscalls: [...SECCOMP_PROFILE.syscalls, { names: ['fork'], action: 'SCMP_ACT_ALLOW' }],
    });
    const world = new FakeWorld();
    const ex = makeExecutor(
      world,
      testConfig(undefined, { seccomp: forkProfile }),
      world.staging({ seccomp: forkProfile })
    );
    expect(await ex.open()).toEqual({ ok: false, reason: 'seccomp-incompatible' });
  });

  test('a changed profile file', async () => {
    const world = new FakeWorld();
    const ex = makeExecutor(
      world,
      testConfig(),
      world.staging({ seccomp: JSON.stringify({ ...SECCOMP_PROFILE, x: 1 }) })
    );
    expect(await ex.open()).toEqual({ ok: false, reason: 'seccomp-incompatible' });
  });

  test('a changed bundle', async () => {
    const world = new FakeWorld();
    const ex = makeExecutor(world, testConfig(), world.staging({ payload: 'other code' }));
    expect(await ex.open()).toEqual({ ok: false, reason: 'payload-mismatch' });
  });
});
