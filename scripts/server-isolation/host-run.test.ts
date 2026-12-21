// The guarded host executor over a fake host (server-workbook-calculation, task 1.3). Test-only.
// Nothing here starts a process, a unit or a container, or reads a host file: `fake-host.ts`
// answers every host effect, and the work directory sits in a new temporary directory.
import { describe, expect, test } from 'bun:test';
import { existsSync, mkdtempSync, readFileSync, readdirSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { hostCommand } from '../../packages/server/src/isolation/host';
import { NAMESPACE_LABEL } from '../../packages/server/src/isolation/naming';
import { FAKE_CGROUP_ROOT, FAKE_COMMIT, FAKE_IMAGE, type FakeOptions, fakeHost } from './fake-host';
import { type RunTool, type ToolResult, hostGuards, reap, runHost } from './host-run';
import { PROBE_CASES, probePlan } from './live-probe';
import { DESIGN_ENVELOPE } from './study-envelope';

const SHA = 'a'.repeat(64);
const NS = 'xisoabc123';

function withRoot(fn: (root: string) => Promise<void>): Promise<void> {
  const root = mkdtempSync(join(tmpdir(), 'host-run-'));
  return fn(root).finally(() => rmSync(root, { recursive: true, force: true }));
}

const work = (root: string) => join(root, 'local/triage/server-isolation', NS);
const plan = () => probePlan({ seccomp: '/pin/profile.json', seccompSha256: SHA, payload: 'test' });
const fake = (root: string, extra: Partial<FakeOptions> = {}) =>
  fakeHost({ root, bundles: ['gate', 'payload', 'probe-supervisor'], ...extra });
/** A probe supervisor that writes the given rows to its result path, the last argument. */
const writes =
  (rows: unknown) =>
  (args: readonly string[]): number => {
    writeFileSync(args[args.length - 1], JSON.stringify(rows));
    return 0;
  };
const passing = PROBE_CASES.test.map((c) => ({ case: c, pass: true }));

describe('the guarded host executor', () => {
  test('runs the probe with the probe command lines, envelope and reap', () =>
    withRoot(async (root) => {
      const h = fake(root, { supervisor: writes(passing) });
      expect(await runHost(plan(), h.port)).toBe(0);
      const w = work(root);
      // The envelope: the fixed slice commands of design section 6.
      const slices = h.tools.filter((t) => t.includes('StartTransientUnit'));
      expect(slices).toEqual([
        [
          '/usr/bin/busctl',
          ...hostCommand({
            kind: 'start-slice',
            unit: `${NS}.slice`,
            limits: DESIGN_ENVELOPE.parent,
          }).args,
        ],
        [
          '/usr/bin/busctl',
          ...hostCommand({
            kind: 'start-slice',
            unit: `${NS}-work.slice`,
            limits: DESIGN_ENVELOPE.work,
          }).args,
        ],
      ]);
      expect(DESIGN_ENVELOPE).toEqual({
        parent: { memoryBytes: 4 * 1024 ** 3, cpuQuotaMicros: 400_000, tasks: 512 },
        work: { memoryBytes: 2 * 1024 ** 3, cpuQuotaMicros: 200_000, tasks: 160 },
      });
      // The supervisor scope and command line of the test payload.
      expect(h.supervisors).toEqual([
        [
          '--user',
          '--scope',
          '--quiet',
          '--collect',
          '--unit',
          `${NS}-sup.scope`,
          '--slice',
          `${NS}.slice`,
          '-p',
          'MemoryMax=1073741824',
          '-p',
          'MemorySwapMax=0',
          '-p',
          'TasksMax=128',
          '-p',
          'CPUWeight=20',
          '--nice=10',
          '--',
          '/usr/bin/node',
          join(w, 'bundles', 'probe-supervisor.mjs'),
          join(w, 'state', 'probe-config.json'),
          join(w, 'results.json'),
        ],
      ]);
      // The proof that the exact tag is absent, the image build, then the reap: only names of
      // this namespace.
      expect(h.tools[0]).toEqual([
        '/usr/bin/docker',
        'image',
        'ls',
        '--quiet',
        '--no-trunc',
        '--filter',
        `reference=${NS}-worker:probe`,
      ]);
      expect(h.tools[1]).toEqual([
        '/usr/bin/docker',
        'build',
        '--quiet',
        '--pull=false',
        '--build-arg',
        'SOURCE_DATE_EPOCH=946684800',
        '--file',
        join(w, 'image', 'Containerfile'),
        '--tag',
        `${NS}-worker:probe`,
        join(w, 'image'),
      ]);
      const reapCalls = h.tools.slice(4).map((t) => t.slice(1).join(' '));
      expect(reapCalls).toEqual([
        `container ls --all --quiet --no-trunc --filter label=${NAMESPACE_LABEL}=${NS}`,
        `--user --no-pager stop ${NS}.slice`,
        `image rm ${NS}-worker:probe`,
        `--user --no-pager list-units --all --plain --no-legend ${NS}.slice ${NS}-*`,
        `container ls --all --quiet --filter label=${NAMESPACE_LABEL}=${NS}`,
        `image ls --quiet --no-trunc --filter reference=${NS}-worker:probe`,
      ]);
      expect(h.kills).toEqual([`${FAKE_CGROUP_ROOT}/${NS}.slice/cgroup.kill`]);
      // The report keeps the probe fields, in order, and only the result and report stay.
      const report = JSON.parse(readFileSync(join(w, 'report.json'), 'utf8'));
      expect(Object.keys(report)).toEqual([
        'namespace',
        'payload',
        'guards',
        'pins',
        'supervisorExit',
        'results',
        'cases',
        'check',
        'storeRemoved',
        'passed',
        'total',
        'reap',
      ]);
      expect(report.reap).toEqual({
        removedContainers: 0,
        cgroupGone: true,
        unitsLeft: false,
        containersLeft: false,
        imageLeft: false,
        transientLeft: 0,
        clean: true,
      });
      expect(report.check).toMatchObject({ ok: true, passed: 21 });
      expect(report.pins).toEqual({
        commit: FAKE_COMMIT,
        seccompSha256: SHA,
        imageId: FAKE_IMAGE,
        node: 'v24.1.0',
        gateBundleSha256: expect.stringMatching(/^[0-9a-f]{64}$/),
        payloadBundleSha256: expect.stringMatching(/^[0-9a-f]{64}$/),
      });
      expect(report.pins.gateBundleSha256).not.toEqual(report.pins.payloadBundleSha256);
      expect(readdirSync(w).sort()).toEqual(['report.json', 'results.json']);
      // The executor configuration pinned the fresh bundles and image.
      expect(h.printed.at(-1)).toContain('"supervisorExit": 0');
      expect(FAKE_IMAGE).toMatch(/^sha256:/);
    }));

  test('defers a busy host before any host change', () =>
    withRoot(async (root) => {
      const h = fake(root);
      h.host.set('/proc/pressure/cpu', 'some avg10=55.00\n');
      expect(hostGuards(h.port).cpuPressure).toBe(false);
      expect(await runHost(plan(), h.port)).toBe(3);
      expect(JSON.parse(h.printed[0])).toMatchObject({ deferred: true });
      expect(h.tools).toEqual([]);
      expect(existsSync(join(root, 'local'))).toBe(false);
    }));

  test('treats an unreadable guard as false, never as a pass', () =>
    withRoot(async (root) => {
      const h = fake(root);
      h.host.delete('/proc/meminfo');
      h.host.delete(`${FAKE_CGROUP_ROOT}/cgroup.subtree_control`);
      const g = hostGuards(h.port);
      expect(g.memory).toBe(false);
      expect(g.delegated).toBe(false);
      expect(await runHost(plan(), h.port)).toBe(3);
    }));

  test('refuses a namespace that is not fresh', () =>
    withRoot(async (root) => {
      const h = fake(root, { suffix: 'ABC123' });
      expect(await runHost(plan(), h.port)).toBe(4);
      expect(h.tools).toEqual([]);
    }));

  test('never builds or removes an image tag that it cannot prove absent', () =>
    withRoot(async (root) => {
      const LISTING = `image ls --quiet --no-trunc --filter reference=${NS}-worker:probe`;
      for (const answer of [
        { status: 0, stdout: `${FAKE_IMAGE}\n` },
        { status: 1, stdout: '' },
        { status: null, stdout: '' },
        { status: 125, stdout: 'error\n' },
      ] satisfies ToolResult[]) {
        let builds = 0;
        const h = fake(root, {
          supervisor: writes(passing),
          build: () => {
            builds += 1;
            throw new Error('build failed');
          },
          tool: (a) => (a.join(' ') === LISTING ? answer : undefined),
        });
        expect(await runHost(plan(), h.port)).toBe(4);
        expect(JSON.parse(h.printed.at(-1)!)).toMatchObject({ namespace: 'in-use' });
        // Only the proof ran: no bundle build, image build, slice, stop or removal.
        expect(h.tools.map((t) => t.slice(1).join(' '))).toEqual([LISTING]);
        expect(builds).toBe(0);
        expect(h.supervisors).toEqual([]);
        expect(h.kills).toEqual([]);
        expect(existsSync(work(root))).toBe(false);
      }
    }));

  test('reaps and removes scratch when a step fails', () =>
    withRoot(async (root) => {
      for (const extra of [
        {
          build: () => {
            throw new Error('build failed');
          },
        },
        { bundles: ['gate', 'payload'] },
        {
          tool: (a: readonly string[]) =>
            a[0] === 'build' ? { status: 1, stdout: '' } : undefined,
        },
        {
          tool: (a: readonly string[]) =>
            a.includes('StartTransientUnit') ? { status: 1, stdout: '' } : undefined,
        },
      ] satisfies Partial<FakeOptions>[]) {
        rmSync(join(root, 'local'), { recursive: true, force: true });
        const h = fake(root, extra);
        expect(await runHost(plan(), h.port)).toBe(1);
        expect(h.supervisors).toEqual([]);
        const w = work(root);
        expect(readdirSync(w)).toEqual(['report.json']);
        const report = JSON.parse(readFileSync(join(w, 'report.json'), 'utf8'));
        expect(typeof report.error).toBe('string');
        expect(report.reap.clean).toBe(true);
      }
    }));

  for (const change of ['dirty', 'changed', 'unknown']) {
    test('a ' + change + ' source revision cannot pin a probe', () =>
      withRoot(async (root) => {
        let built = false;
        const h = fake(root, {
          supervisor: writes(passing),
          build: () => {
            built = true;
          },
          git: ([op]) => {
            if (change === 'unknown') return { status: 1, stdout: '' };
            if (op === 'rev-parse')
              return {
                status: 0,
                stdout: change === 'changed' && built ? 'e'.repeat(40) : FAKE_COMMIT,
              };
            return { status: 0, stdout: change === 'dirty' ? '?? source.ts' : '' };
          },
        });
        expect(await runHost(plan(), h.port)).toBe(0);
        const report = JSON.parse(readFileSync(join(work(root), 'report.json'), 'utf8'));
        expect(report.pins.commit).toBeNull();
      })
    );
  }

  test('fails a passing probe when the reap is not clean', () =>
    withRoot(async (root) => {
      let built = false;
      const h = fake(root, {
        supervisor: writes(passing),
        tool: (a) => {
          if (a[0] === 'build') built = true;
          return built && a[0] === 'image' && a[1] === 'ls'
            ? { status: 0, stdout: `${FAKE_IMAGE}\n` }
            : undefined;
        },
      });
      expect(await runHost(plan(), h.port)).toBe(1);
      const report = JSON.parse(readFileSync(join(work(root), 'report.json'), 'utf8'));
      expect(report.check.ok).toBe(true);
      expect(report.reap).toMatchObject({ imageLeft: true, clean: false });
    }));

  test('fails on a failed case or a nonzero supervisor exit', () =>
    withRoot(async (root) => {
      const failing = passing.map((r, i) => (i === 4 ? { ...r, pass: false } : r));
      let h = fake(root, { supervisor: writes(failing) });
      expect(await runHost(plan(), h.port)).toBe(1);
      rmSync(join(root, 'local'), { recursive: true, force: true });
      h = fake(root, {
        supervisor: (a) => {
          writes(passing)(a);
          return 1;
        },
      });
      expect(await runHost(plan(), h.port)).toBe(1);
    }));

  test('leaves unassigned worker names alone during cleanup', () =>
    withRoot(async (root) => {
      const names = [
        `/${NS}x-w1`,
        `/${NS}-w0`,
        `/${NS}-w01`,
        `/${NS}-w9007199254740992`,
        `/${NS}-w1-copy`,
      ];
      const ids = names.map((_, i) => String(i + 1).repeat(64));
      const removed: string[] = [];
      const h = fake(root, {
        supervisor: writes(passing),
        tool: (a) => {
          if (a.join(' ').includes('ls --all --quiet --no-trunc'))
            return { status: 0, stdout: ids.join('\n') };
          if (a[0] === 'container' && a[1] === 'inspect')
            return { status: 0, stdout: names[ids.indexOf(a[4])]! };
          if (a[0] === 'container' && a[1] === 'rm') removed.push(a[3]);
          return undefined;
        },
      });
      await runHost(plan(), h.port);
      expect(removed).toEqual([]);
    }));

  test('removes only containers with the namespace name', () =>
    withRoot(async (root) => {
      const own = 'd'.repeat(64);
      const other = 'e'.repeat(64);
      const removed: string[] = [];
      const h = fake(root, {
        supervisor: writes(passing),
        tool: (a) => {
          if (a.join(' ').includes('ls --all --quiet --no-trunc'))
            return { status: 0, stdout: `${own}\n${other}\nnot-an-id\n` };
          if (a[1] === 'inspect' && a[0] === 'container')
            return { status: 0, stdout: a[4] === own ? `/${NS}-w1\n` : '/xisozzz999-w1\n' };
          if (a[1] === 'rm') {
            removed.push(a[3]);
            return { status: 0, stdout: '' };
          }
          return undefined;
        },
      });
      expect(await runHost(plan(), h.port)).toBe(0);
      expect(removed).toEqual([own]);
    }));
});

describe('the final reap listings', () => {
  const TAG = `${NS}-worker:probe`;
  const UNITS = `--user --no-pager list-units --all --plain --no-legend ${NS}.slice ${NS}-*`;
  const LEFT = `container ls --all --quiet --filter label=${NAMESPACE_LABEL}=${NS}`;
  const IMAGE = `image ls --quiet --no-trunc --filter reference=${TAG}`;
  const FAILED: ToolResult = { status: 1, stdout: '' };
  const TIMED_OUT: ToolResult = { status: null, stdout: '' };

  /** Reap over the fake host. `answer` replaces the result of one exact call. */
  function reapWith(
    root: string,
    answer: (call: string) => ToolResult | undefined,
    tag: string | null = TAG
  ) {
    const h = fakeHost({ root });
    const calls: string[] = [];
    const run: RunTool = (tool, args) => {
      const call = args.join(' ');
      calls.push(call);
      return answer(call) ?? h.port.tool(tool, args, {}, 0);
    };
    return { proof: reap(NS, tag, h.port.uid(), run, h.port), calls };
  }

  test('is clean only when every final listing succeeds and is empty', () =>
    withRoot(async (root) => {
      const { proof, calls } = reapWith(root, () => undefined);
      expect(proof).toMatchObject({
        unitsLeft: false,
        containersLeft: false,
        imageLeft: false,
        clean: true,
      });
      expect(calls.slice(-3)).toEqual([UNITS, LEFT, IMAGE]);
      // No `image inspect`: a nonzero status there would also mean a timeout.
      expect(calls.some((c) => c.startsWith('image inspect'))).toBe(false);
    }));

  for (const [name, call, field] of [
    ['unit listing', UNITS, 'unitsLeft'],
    ['container listing', LEFT, 'containersLeft'],
    ['image listing', IMAGE, 'imageLeft'],
  ] as const) {
    for (const [how, result] of [
      ['fails', FAILED],
      ['times out', TIMED_OUT],
      ['fails with output', { status: 125, stdout: 'error\n' }],
    ] as const) {
      test(`reports the ${name} as left when it ${how}`, () =>
        withRoot(async (root) => {
          const { proof } = reapWith(root, (c) => (c === call ? result : undefined));
          expect(proof).toMatchObject({ [field]: true, clean: false });
        }));
    }
  }

  test('reports a listed image or container as left', () =>
    withRoot(async (root) => {
      let r = reapWith(root, (c) =>
        c === IMAGE ? { status: 0, stdout: `${FAKE_IMAGE}\n` } : undefined
      );
      expect(r.proof).toMatchObject({ imageLeft: true, clean: false });
      r = reapWith(root, (c) =>
        c === LEFT ? { status: 0, stdout: `${'d'.repeat(12)}\n` } : undefined
      );
      expect(r.proof).toMatchObject({ containersLeft: true, clean: false });
      r = reapWith(root, (c) =>
        c === UNITS ? { status: 0, stdout: `${NS}.slice loaded\n` } : undefined
      );
      expect(r.proof).toMatchObject({ unitsLeft: true, clean: false });
    }));

  test('lists no image for a sibling namespace, which owns none', () =>
    withRoot(async (root) => {
      const { proof, calls } = reapWith(
        root,
        (c) => (c.startsWith('image') ? FAILED : undefined),
        null
      );
      expect(proof).toMatchObject({ imageLeft: false, clean: true });
      expect(calls.some((c) => c.startsWith('image'))).toBe(false);
    }));

  test('fails a passing probe when a final listing fails', () =>
    withRoot(async (root) => {
      for (const call of [UNITS, LEFT, IMAGE]) {
        // Only the final listings fail; the image proof before the build succeeds.
        let built = false;
        const h = fake(root, {
          supervisor: writes(passing),
          tool: (a) => {
            if (a[0] === 'build') built = true;
            return built && a.join(' ') === call ? TIMED_OUT : undefined;
          },
        });
        expect(await runHost(plan(), h.port)).toBe(1);
        // The probe ran and passed: only the final listing fails the run.
        expect(h.supervisors).toHaveLength(1);
        const report = JSON.parse(readFileSync(join(work(root), 'report.json'), 'utf8'));
        expect(report.check.ok).toBe(true);
        expect(report.reap.clean).toBe(false);
        rmSync(join(root, 'local'), { recursive: true, force: true });
      }
    }));
});
