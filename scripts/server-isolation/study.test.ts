// The study launcher over a fake host (server-workbook-calculation task 1.4). Test-only. Nothing
// here starts a process, a unit or a container, reads a host file or runs a stress case: the fake
// host answers every host effect, and a fake supervisor reads the generated configuration and
// writes tiny synthetic outputs in a new temporary directory.
import { describe, expect, test } from 'bun:test';
import { createHash } from 'node:crypto';
import {
  existsSync,
  mkdirSync,
  mkdtempSync,
  readFileSync,
  readdirSync,
  rmSync,
  symlinkSync,
  writeFileSync,
} from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import {
  FAKE_CGROUP_ROOT,
  FAKE_COMMIT,
  FAKE_IMAGE,
  FAKE_UID,
  type FakeOptions,
  fakeHost,
} from './fake-host';
import {
  STUDY_SIBLINGS,
  launchStudy,
  parseStudyArgs,
  preflightStudy,
  studyGuards,
  studyLockPath,
} from './study';
import { STUDY_KINDS, type StudyRunConfig, readStudyConfig } from './study-envelope';

const PROFILE_SHA = 'f'.repeat(64);
const NS = 'xstuabc123';
/** The per-user run lock: a key of the fake host map, never a real file. */
const LOCK = studyLockPath(FAKE_UID);
const limits = STUDY_KINDS.limits;

interface Ctx {
  readonly root: string;
  readonly seccomp: string;
  readonly seccompSha: string;
  argv(extra?: string[]): string[];
  work(): string;
}

function withStudy(fn: (c: Ctx) => Promise<void>): Promise<void> {
  const root = mkdtempSync(join(tmpdir(), 'study-'));
  for (const rel of [
    limits.supervisor,
    limits.payload,
    limits.profileModule,
    limits.catalogModule,
  ]) {
    mkdirSync(join(root, rel, '..'), { recursive: true });
    writeFileSync(join(root, rel), '// synthetic\n');
  }
  const seccomp = join(root, 'seccomp.json');
  const text = '{"defaultAction":"SCMP_ACT_ERRNO"}\n';
  writeFileSync(seccomp, text);
  const seccompSha = createHash('sha256').update(text).digest('hex');
  const c: Ctx = {
    root,
    seccomp,
    seccompSha,
    argv: (extra = []) => [
      '--kind',
      'limits',
      '--seccomp',
      seccomp,
      '--seccomp-sha256',
      seccompSha,
      '--profile-sha256',
      PROFILE_SHA,
      ...extra,
    ],
    work: () => join(root, 'local/triage/server-isolation', NS),
  };
  return fn(c).finally(() => rmSync(root, { recursive: true, force: true }));
}

const MODULES = {
  [limits.profileModule]: { PROFILE_ID: limits.profileId, profileSha256: () => PROFILE_SHA },
  [limits.catalogModule]: { CASE_IDS: [...limits.cases] },
};

type Behavior = (config: StudyRunConfig) => number;
/** A fake study supervisor: reads its configuration as the real entry does, then acts. */
const studySupervisor =
  (behave: Behavior) =>
  (args: readonly string[]): number => {
    const read = readStudyConfig(args[args.length - 1]);
    if (!read.ok) throw new Error(`config ${read.reason}`);
    return behave(read.value);
  };
const honest: Behavior = (cfg) => {
  writeFileSync(
    cfg.outputs.results,
    JSON.stringify(cfg.cases.map((c) => ({ case: c, pass: true, detail: 1 })))
  );
  writeFileSync(
    cfg.outputs.evidence,
    JSON.stringify({
      schema: limits.evidenceSchema,
      profile: cfg.profile,
      pins: cfg.pins,
      cases: [],
    })
  );
  writeFileSync(cfg.outputs.store, 'x');
  rmSync(cfg.outputs.store);
  return 0;
};

const study = (c: Ctx, extra: Partial<FakeOptions> = {}) =>
  fakeHost({ root: c.root, modules: MODULES, supervisor: studySupervisor(honest), ...extra });
const report = (c: Ctx) => JSON.parse(readFileSync(join(c.work(), 'report.json'), 'utf8'));

describe('study arguments', () => {
  test('parse strictly, with fixed kinds and repeatable cases', () => {
    const base = ['--kind', 'limits', '--seccomp', '/p', '--seccomp-sha256', 'a'.repeat(64)];
    const full = [...base, '--profile-sha256', 'b'.repeat(64)];
    const ok = parseStudyArgs([...full, '--case', 'cpu', '--case', 'memory']);
    expect(ok.ok && ok.value).toEqual({
      kind: 'limits',
      seccomp: '/p',
      seccompSha256: 'a'.repeat(64),
      profileSha256: 'b'.repeat(64),
      cases: ['cpu', 'memory'],
    });
    expect(parseStudyArgs([...full.slice(0, 1), '../x', ...full.slice(2)])).toEqual({
      ok: false,
      reason: 'kind-unknown',
    });
    for (const bad of [
      [],
      base,
      [...full, '--kind', 'limits'],
      [...full, '--plugin', 'x.ts'],
      [...full, '--case'],
      [...full, '--case', ''],
      [...full, '--case', '--kind'],
      [...base, '--profile-sha256', 'B'.repeat(64)],
      [...full, ...Array.from({ length: 33 }, () => ['--case', 'cpu']).flat()],
    ])
      expect(parseStudyArgs(bad).ok).toBe(false);
  });
});

describe('study refusals before any host change', () => {
  const cases: [
    string,
    (c: Ctx) => { argv?: string[]; extra?: Partial<FakeOptions>; prep?: () => void },
  ][] = [
    ['source-missing', (c) => ({ argv: c.argv().map((a) => (a === 'limits' ? 'formula' : a)) })],
    ['cases-unknown', (c) => ({ argv: c.argv(['--case', 'stress']) })],
    ['cases-unknown', (c) => ({ argv: c.argv(['--case', 'cpu', '--case', 'cpu']) })],
    // The formula study needs both passes: either case alone is refused before any host change.
    ...(['normal', 'slowdown-4x'] as const).map((one): [string, (c: Ctx) => { argv: string[] }] => [
      'cases-incomplete',
      (c) => ({ argv: c.argv(['--case', one]).map((a) => (a === 'limits' ? 'formula' : a)) }),
    ]),
    [
      'cases-unknown',
      (c) => ({
        argv: c
          .argv(['--case', 'normal', '--case', 'cpu'])
          .map((a) => (a === 'limits' ? 'formula' : a)),
      }),
    ],
    ['source-missing', (c) => ({ prep: () => rmSync(join(c.root, limits.payload)) })],
    ['source-missing', (c) => ({ prep: () => rmSync(join(c.root, limits.supervisor)) })],
    [
      'seccomp-unverified',
      (c) => ({ argv: c.argv().map((a) => (a === c.seccompSha ? '0'.repeat(64) : a)) }),
    ],
    ['seccomp-unverified', (c) => ({ prep: () => rmSync(c.seccomp) })],
    [
      'seccomp-unverified',
      (c) => ({
        prep: () => {
          const real = `${c.seccomp}.real`;
          writeFileSync(real, readFileSync(c.seccomp));
          rmSync(c.seccomp);
          symlinkSync(real, c.seccomp);
        },
      }),
    ],
    [
      'profile-unverified',
      () => ({ extra: { modules: { [limits.catalogModule]: MODULES[limits.catalogModule] } } }),
    ],
    [
      'profile-unverified',
      () => ({
        extra: {
          modules: {
            ...MODULES,
            [limits.profileModule]: {
              PROFILE_ID: limits.profileId,
              profileSha256: () => 'e'.repeat(64),
            },
          },
        },
      }),
    ],
    [
      'profile-unverified',
      () => ({
        extra: {
          modules: {
            ...MODULES,
            [limits.profileModule]: { PROFILE_ID: 'other/1', profileSha256: () => PROFILE_SHA },
          },
        },
      }),
    ],
    [
      'profile-unverified',
      () => ({
        extra: {
          modules: {
            ...MODULES,
            [limits.profileModule]: {
              PROFILE_ID: limits.profileId,
              profileSha256: () => {
                throw new Error('x');
              },
            },
          },
        },
      }),
    ],
    [
      'cases-unverified',
      () => ({
        extra: {
          modules: {
            ...MODULES,
            [limits.catalogModule]: { CASE_IDS: [...limits.cases].reverse() },
          },
        },
      }),
    ],
    [
      'cases-unverified',
      () => ({
        extra: {
          modules: { ...MODULES, [limits.catalogModule]: { CASE_IDS: [...limits.cases, 'extra'] } },
        },
      }),
    ],
    ['commit-unknown', () => ({ extra: { git: () => ({ status: 128, stdout: '' }) } })],
    [
      'tree-dirty',
      () => ({
        extra: {
          git: (a) =>
            a[0] === 'rev-parse'
              ? { status: 0, stdout: FAKE_COMMIT }
              : { status: 0, stdout: ' M x.ts\n' },
        },
      }),
    ],
  ];
  for (const [reason, setup] of cases)
    test(`refuse ${reason}`, () =>
      withStudy(async (c) => {
        const s = setup(c);
        s.prep?.();
        const h = study(c, s.extra);
        expect(await launchStudy(s.argv ?? c.argv(), h.port)).toBe(5);
        expect(h.printed).toEqual([JSON.stringify({ refused: reason })]);
        expect(h.tools).toEqual([]);
        expect(h.supervisors).toEqual([]);
        expect(existsSync(join(c.root, 'local'))).toBe(false);
      }));

  test('selects cases in catalog order and keeps only known ones', () =>
    withStudy(async (c) => {
      const h = study(c);
      const parsed = parseStudyArgs(c.argv(['--case', 'cleanup', '--case', 'memory']));
      if (!parsed.ok) throw new Error('parse');
      const pre = await preflightStudy(parsed.value, h.port);
      expect(pre.ok && pre.value.cases).toEqual(['memory', 'cleanup']);
      expect(pre.ok && pre.value.commit).toBe(FAKE_COMMIT);
    }));
});

describe('busy host', () => {
  test('defers while another run holds units, transient files or the lock', () =>
    withStudy(async (c) => {
      const busy: [string, Partial<FakeOptions>, (h: ReturnType<typeof study>) => void][] = [
        [
          'units',
          {
            tool: (a) =>
              a.includes('xiso*')
                ? { status: 0, stdout: 'xisoabc999.slice loaded active\n' }
                : undefined,
          },
          () => {},
        ],
        [
          'listing',
          { tool: (a) => (a.includes('xiso*') ? { status: 1, stdout: '' } : undefined) },
          () => {},
        ],
        [
          'transient',
          {},
          (h) => h.host.set('/run/user/1000/systemd/transient/xstuqqq999u.slice', ''),
        ],
      ];
      for (const [, extra, prep] of busy) {
        const h = study(c, extra);
        prep(h);
        expect(studyGuards(h.port).idle).toBe(false);
        expect(await launchStudy(c.argv(), h.port)).toBe(3);
        expect(h.supervisors).toEqual([]);
        expect(existsSync(c.work())).toBe(false);
        expect(h.host.has(LOCK)).toBe(false);
      }
      const h = study(c);
      h.host.set(LOCK, '');
      expect(await launchStudy(c.argv(), h.port)).toBe(3);
      expect(h.tools).toEqual([]);
      expect(h.supervisors).toEqual([]);
      expect(existsSync(c.work())).toBe(false);
      expect(h.host.has(LOCK)).toBe(true);
    }));

  test('holds one lock per user across checkouts, also while a run builds its bundles', () =>
    withStudy((c) =>
      withStudy(async (d) => {
        // The lock is a file of the user runtime directory: no checkout path is part of it.
        expect(studyLockPath(FAKE_UID)).toBe(`/run/user/${FAKE_UID}/xlsx-editor-study.lock`);
        const h = study(c);
        let second: number | undefined;
        let heldDuringBuild = false;
        // The second checkout launches on the same host and user while the first run holds
        // the lock inside its bundle build, before it creates a unit.
        const other = { ...h.port, root: d.root, randomSuffix: () => 'def123' };
        const first = {
          ...h.port,
          buildBundles: async (outDir: string) => {
            heldDuringBuild = h.host.has(LOCK);
            second = await launchStudy(d.argv(), other);
            return h.port.buildBundles(outDir);
          },
        };
        expect(await launchStudy(c.argv(), first)).toBe(0);
        expect(heldDuringBuild).toBe(true);
        expect(second).toBe(3);
        expect(h.supervisors).toHaveLength(1);
        expect(h.tools.some((t) => t.join(' ').includes('xstudef123'))).toBe(false);
        expect(existsSync(join(d.root, 'local/triage/server-isolation/xstudef123'))).toBe(false);
        expect(h.host.has(LOCK)).toBe(false);
        // A reap from the other checkout also waits for the lock.
        h.host.set(LOCK, '');
        expect(await launchStudy(['--reap', NS], other)).toBe(3);
        expect(h.host.has(LOCK)).toBe(true);
      })
    ));

  test('takes the lock only in an existing runtime directory of the user', () =>
    withStudy(async (c) => {
      const h = study(c);
      expect(h.port.lock(`/run/user/${FAKE_UID + 1}/xlsx-editor-study.lock`)).toBe(false);
      expect(h.port.lock(LOCK)).toBe(true);
      expect(h.port.lock(LOCK)).toBe(false);
      h.port.unlock(LOCK);
      expect(h.host.has(LOCK)).toBe(false);
    }));

  test('never removes an image tag that exists before the run', () =>
    withStudy(async (c) => {
      let builds = 0;
      const h = study(c, {
        build: () => {
          builds += 1;
          throw new Error('build failed');
        },
        tool: (a) =>
          a.join(' ') === `image ls --quiet --no-trunc --filter reference=${NS}-worker:probe`
            ? { status: 0, stdout: `${FAKE_IMAGE}\n` }
            : undefined,
      });
      expect(await launchStudy(c.argv(), h.port)).toBe(4);
      expect(builds).toBe(0);
      expect(h.supervisors).toEqual([]);
      expect(h.kills).toEqual([]);
      for (const t of h.tools)
        expect(t.slice(1).some((a) => ['build', 'stop', 'rm', 'call'].includes(a))).toBe(false);
      expect(existsSync(c.work())).toBe(false);
      expect(h.host.has(LOCK)).toBe(false);
    }));

  test('leaves a namespace or its sibling alone when it is in use', () =>
    withStudy(async (c) => {
      for (const taken of [NS, `${NS}u`]) {
        const h = study(c, {
          tool: (a) =>
            a.includes(`${taken}.slice`) && a.includes('list-units')
              ? { status: 0, stdout: `${taken}.slice loaded active\n` }
              : undefined,
        });
        expect(await launchStudy(c.argv(), h.port)).toBe(4);
        expect(h.supervisors).toEqual([]);
        // Only the listings ran: no build, no slice, no stop, no removal.
        for (const t of h.tools)
          expect(t.slice(1).some((a) => ['build', 'stop', 'rm', 'call'].includes(a))).toBe(false);
        expect(h.kills).toEqual([]);
        expect(existsSync(c.work())).toBe(false);
        expect(h.host.has(LOCK)).toBe(false);
      }
      const h = study(c);
      h.host.set(`${FAKE_CGROUP_ROOT}/${NS}u.slice/cgroup.procs`, '');
      expect(await launchStudy(c.argv(), h.port)).toBe(4);
      expect(h.kills).toEqual([]);
    }));
});

describe('a study run', () => {
  test('pins the run, verifies the envelope, keeps only its outputs and reaps both namespaces', () =>
    withStudy(async (c) => {
      const h = study(c);
      expect(await launchStudy(c.argv(), h.port)).toBe(0);
      expect(readdirSync(c.work()).sort()).toEqual([
        'evidence.json',
        'report.json',
        'results.json',
      ]);
      expect(h.host.has(LOCK)).toBe(false);
      const r = report(c);
      expect(r).toMatchObject({
        namespace: 'fresh',
        kind: 'limits',
        cases: limits.cases.map((id) => ({ case: id, pass: true })),
        profile: { id: limits.profileId, sha256: PROFILE_SHA },
        envelope: { parent: 'verified', work: 'verified' },
        supervisorExit: 0,
        results: 'read',
        evidence: 'read',
        storeRemoved: true,
        unexpectedOutputs: 0,
        check: { ok: true, passed: 9, total: 9 },
      });
      expect(r.pins).toMatchObject({
        commit: FAKE_COMMIT,
        seccompSha256: c.seccompSha,
        imageId: FAKE_IMAGE,
        node: 'v24.1.0',
      });
      expect(Object.keys(r.reap.siblings)).toEqual([...STUDY_SIBLINGS]);
      expect(r.reap).toMatchObject({
        clean: true,
        siblings: { u: { clean: true, imageLeft: false } },
      });
      // The supervisor ran in the study scope with one argument: the configuration.
      const sup = h.supervisors[0];
      expect(sup.slice(0, 8)).toEqual([
        '--user',
        '--scope',
        '--quiet',
        '--collect',
        '--unit',
        `${NS}-sup.scope`,
        '--slice',
        `${NS}.slice`,
      ]);
      expect(sup.slice(-5)).toEqual([
        '/usr/bin/node',
        '--max-semi-space-size=2',
        '--max-old-space-size=128',
        join(c.work(), 'bundles', 'study.mjs'),
        join(c.work(), 'state', 'study-config.json'),
      ]);
      // The reap stopped the sibling slice but never built or started anything for it.
      const flat = h.tools.map((t) => t.join(' '));
      expect(flat.some((t) => t.includes(`stop ${NS}u.slice`))).toBe(true);
      expect(flat.some((t) => t.includes('StartTransientUnit') && t.includes(`${NS}u`))).toBe(
        false
      );
      expect(flat.some((t) => t.includes(`image rm ${NS}u`))).toBe(false);
    }));

  test('a change during the build stops the study before dispatch', () =>
    withStudy(async (c) => {
      let built = false;
      const h = study(c, {
        build: () => {
          built = true;
        },
        git: ([op]) => ({
          status: 0,
          stdout: op === 'rev-parse' ? (built ? 'a'.repeat(40) : FAKE_COMMIT) : '',
        }),
      });
      expect(await launchStudy(c.argv(), h.port)).toBe(1);
      expect(h.supervisors).toHaveLength(0);
      expect(report(c)).toMatchObject({ error: 'revision-changed', reap: { clean: true } });
    }));

  test('runs only the selected cases', () =>
    withStudy(async (c) => {
      let seen: readonly string[] = [];
      const h = study(c, {
        supervisor: studySupervisor((cfg) => {
          seen = cfg.cases;
          return honest(cfg);
        }),
      });
      expect(await launchStudy(c.argv(['--case', 'refusal']), h.port)).toBe(0);
      expect(seen).toEqual(['refusal']);
    }));

  for (const settling of [true, false]) {
    test(
      settling ? 'waits for both limits to take effect' : 'refuses limits from different readings',
      () =>
        withStudy(async (c) => {
          const h = study(c);
          const read = h.port.readText;
          let delays = 0;
          h.port.delay = async (ms) => {
            expect(ms).toBe(25);
            expect(h.supervisors).toHaveLength(0);
            delays++;
          };
          h.port.readText = (path) => {
            if (path.endsWith('.slice/memory.max') && (!settling || delays < 2)) {
              if (path.endsWith('-work.slice/memory.max') === (delays % 2 === 0)) return 'max';
            }
            return read(path);
          };
          expect(await launchStudy(c.argv(), h.port)).toBe(settling ? 0 : 1);
          expect(delays).toBe(settling ? 2 : 20);
          expect(h.supervisors).toHaveLength(settling ? 1 : 0);
          expect(report(c).reap.clean).toBe(true);
        })
    );
  }

  for (const envelope of ['wrong', 'absent'] as const)
    test(`never dispatches with an envelope that is ${envelope}`, () =>
      withStudy(async (c) => {
        const h = study(c, { envelope });
        expect(await launchStudy(c.argv(), h.port)).toBe(1);
        expect(h.supervisors).toEqual([]);
        const r = report(c);
        expect(r.error).toBe('envelope-unverified');
        expect(r.envelope.parent).toBe(envelope === 'wrong' ? 'mismatch' : 'unreadable');
        expect(r.reap.clean).toBe(true);
        expect(readdirSync(c.work())).toEqual(['report.json']);
      }));

  test('never dispatches when the profile file changes after the preflight', () =>
    withStudy(async (c) => {
      const h = study(c, { build: () => writeFileSync(c.seccomp, '{}') });
      expect(await launchStudy(c.argv(), h.port)).toBe(1);
      expect(h.supervisors).toEqual([]);
      expect(report(c).error).toBe('seccomp-changed');
    }));

  test('never dispatches without the study bundle', () =>
    withStudy(async (c) => {
      const h = study(c, { bundles: ['gate', 'payload'] });
      expect(await launchStudy(c.argv(), h.port)).toBe(1);
      expect(h.supervisors).toEqual([]);
      expect(report(c).error).toBe('bundle missing');
    }));

  const faults: [string, Behavior, Record<string, unknown>][] = [
    [
      'evidence with other pins',
      (cfg) => honest({ ...cfg, pins: { ...cfg.pins, commit: '0'.repeat(40) } }),
      { evidence: 'pins' },
    ],
    [
      'evidence with another profile',
      (cfg) => honest({ ...cfg, profile: { ...cfg.profile, sha256: '0'.repeat(64) } }),
      { evidence: 'profile' },
    ],
    [
      'no evidence',
      (cfg) => {
        honest(cfg);
        rmSync(cfg.outputs.evidence);
        return 0;
      },
      { evidence: 'missing' },
    ],
    [
      'evidence over the cap',
      (cfg) => {
        honest(cfg);
        writeFileSync(cfg.outputs.evidence, ' '.repeat(1024 * 1024 + 1));
        return 0;
      },
      { evidence: 'too-large' },
    ],
    [
      'a label only the probe knows',
      (cfg) => {
        honest(cfg);
        writeFileSync(cfg.outputs.results, JSON.stringify([{ case: 'open', pass: true }]));
        return 0;
      },
      { results: 'malformed', cases: [], check: null },
    ],
    [
      'a non-boolean answer',
      (cfg) => {
        honest(cfg);
        writeFileSync(cfg.outputs.results, JSON.stringify([{ case: cfg.cases[0], pass: 1 }]));
        return 0;
      },
      { results: 'malformed', cases: [], check: null },
    ],
    [
      'a failed case',
      (cfg) => {
        honest(cfg);
        writeFileSync(
          cfg.outputs.results,
          JSON.stringify(cfg.cases.map((id, i) => ({ case: id, pass: i !== 0 })))
        );
        return 1;
      },
      { check: { ok: false, reason: 'case-failed' } },
    ],
    [
      'a reordered result',
      (cfg) => {
        honest(cfg);
        writeFileSync(
          cfg.outputs.results,
          JSON.stringify([...cfg.cases].reverse().map((id) => ({ case: id, pass: true })))
        );
        return 0;
      },
      { check: { ok: false, reason: 'cases-mismatch' } },
    ],
    [
      'a store left behind',
      (cfg) => {
        honest(cfg);
        writeFileSync(cfg.outputs.store, 'x');
        return 0;
      },
      { storeRemoved: false },
    ],
    [
      'an extra output',
      (cfg) => {
        honest(cfg);
        writeFileSync(join(cfg.outputs.results, '..', 'dump.bin'), 'x');
        return 0;
      },
      { unexpectedOutputs: 1 },
    ],
    ['a timeout', () => null as unknown as number, { supervisorExit: null, results: 'missing' }],
  ];
  for (const [name, behave, expected] of faults)
    test(`fails on ${name}, reaps and keeps only the named outputs`, () =>
      withStudy(async (c) => {
        const h = study(c, { supervisor: studySupervisor(behave) });
        expect(await launchStudy(c.argv(), h.port)).toBe(1);
        const r = report(c);
        expect(r).toMatchObject(expected);
        expect(r.reap.clean).toBe(true);
        for (const entry of readdirSync(c.work()))
          expect(['evidence.json', 'report.json', 'results.json']).toContain(entry);
        expect(h.host.has(LOCK)).toBe(false);
      }));

  test('fails when the sibling namespace is not clean after the run', () =>
    withStudy(async (c) => {
      let after = false;
      const h = study(c, {
        supervisor: studySupervisor((cfg) => {
          after = true;
          return honest(cfg);
        }),
        tool: (a) =>
          after && a.includes('list-units') && a.includes(`${NS}u.slice`)
            ? { status: 0, stdout: `${NS}u.slice loaded active\n` }
            : undefined,
      });
      expect(await launchStudy(c.argv(), h.port)).toBe(1);
      const r = report(c);
      expect(r.reap.clean).toBe(false);
      expect(r.reap.siblings.u).toMatchObject({ unitsLeft: true, clean: false });
    }));
});

describe('reap after an interrupted run', () => {
  test('reaps one study namespace and its sibling, and keeps the outputs', () =>
    withStudy(async (c) => {
      const h = study(c);
      mkdirSync(join(c.work(), 'state'), { recursive: true });
      mkdirSync(join(c.work(), 'bundles'), { recursive: true });
      writeFileSync(join(c.work(), 'results.json'), '[]');
      h.host.set(`${FAKE_CGROUP_ROOT}/${NS}.slice/cgroup.procs`, '1\n');
      expect(await launchStudy(['--reap', NS], h.port)).toBe(0);
      expect(h.kills).toEqual([`${FAKE_CGROUP_ROOT}/${NS}.slice/cgroup.kill`]);
      expect(readdirSync(c.work())).toEqual(['results.json']);
      const flat = h.tools.map((t) => t.slice(1).join(' '));
      expect(flat).toContain(`--user --no-pager stop ${NS}.slice`);
      expect(flat).toContain(`--user --no-pager stop ${NS}u.slice`);
      expect(flat.filter((t) => t.startsWith('image rm'))).toEqual([`image rm ${NS}-worker:probe`]);
      const out = JSON.parse(h.printed.at(-1)!);
      expect(out.reap).toMatchObject({ clean: true, siblings: { u: { clean: true } } });
      expect(h.host.has(LOCK)).toBe(false);
    }));

  test('refuses another name, extra arguments or a held lock', () =>
    withStudy(async (c) => {
      for (const argv of [
        ['--reap', 'xisoabc123'],
        ['--reap', `${NS}u`],
        ['--reap', '../x'],
        ['--reap'],
        ['--reap', NS, '--kind', 'limits'],
      ]) {
        const h = study(c);
        expect(await launchStudy(argv, h.port)).toBe(2);
        expect(h.tools).toEqual([]);
      }
      const h = study(c);
      h.host.set(LOCK, '');
      expect(await launchStudy(['--reap', NS], h.port)).toBe(3);
      expect(h.tools).toEqual([]);
    }));

  test('reports a sibling that stays', () =>
    withStudy(async (c) => {
      const h = study(c, {
        tool: (a) =>
          a.includes('list-units') && a.includes(`${NS}u.slice`)
            ? { status: 0, stdout: `${NS}u.slice loaded active\n` }
            : undefined,
      });
      expect(await launchStudy(['--reap', NS], h.port)).toBe(1);
      expect(JSON.parse(h.printed.at(-1)!).reap).toMatchObject({
        clean: false,
        siblings: { u: { unitsLeft: true } },
      });
    }));
});
