// The complete qualification path over a simulated host. No units, containers or jobs start.
import { expect, test } from 'bun:test';
import { createHash } from 'node:crypto';
import { mkdtempSync, mkdirSync, writeFileSync, rmSync, existsSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, dirname } from 'node:path';
import { FAKE_COMMIT, FAKE_IMAGE, FAKE_UID, fakeHost } from '../server-isolation/fake-host';
import { readStudyConfig, STUDY_KINDS } from '../server-isolation/study-envelope';
import { studyLockPath } from '../server-isolation/study';
import { probeReport, studyEvidence } from './fixtures';
import { profileSha256 } from './profile';
import { qualify } from './qualify';

type Fault =
  | 'busy'
  | 'subset'
  | 'lock'
  | 'preflight'
  | 'image-in-use'
  | 'listing-failed'
  | 'tag-not-created'
  | `pin-${1 | 2 | 3}-${'gateBundleSha256' | 'payloadBundleSha256'}`
  | 'new-image'
  | 'tag-replaced'
  | 'probe-failed'
  | 'rm-failed'
  | 'still-here'
  | 'changed-revision'
  | 'dirty-at-end'
  | 'missing-proof';
const other = 'sha256:' + '1'.repeat(64);

async function series(fault?: Fault) {
  const root = mkdtempSync(join(tmpdir(), 'limits-series-'));
  try {
    const spec = STUDY_KINDS.limits;
    for (const rel of [spec.supervisor, spec.payload, spec.profileModule, spec.catalogModule]) {
      const name = join(root, rel);
      mkdirSync(dirname(name), { recursive: true });
      writeFileSync(name, '// synthetic\n');
    }
    const file = join(root, 'policy.json');
    const bytes = '{}';
    writeFileSync(file, bytes);
    const args = [
      '--seccomp',
      file,
      '--seccomp-sha256',
      createHash('sha256').update(bytes).digest('hex'),
      '--profile-sha256',
      profileSha256(),
    ];
    if (fault === 'subset') args.push('--case', 'cpu');
    if (fault === 'preflight') args[3] = 'c'.repeat(64);
    const lock = studyLockPath(FAKE_UID);
    const first = join(root, 'local/triage/server-isolation/xiso000001');
    let tag = fault === 'image-in-use' ? other : '';
    let suffix = 0,
      builds = 0,
      runs = 0,
      added = 0,
      removed = 0;
    const host = fakeHost({
      root,
      bundles: ['gate', 'payload', 'probe-supervisor', 'probe-resident', 'study'],
      modules: {
        [spec.profileModule]: { PROFILE_ID: spec.profileId, profileSha256 },
        [spec.catalogModule]: { CASE_IDS: [...spec.cases] },
      },
      git: (args) => ({
        status: 0,
        stdout:
          args[0] === 'rev-parse'
            ? fault === 'changed-revision' && runs >= 1
              ? 'd'.repeat(40)
              : FAKE_COMMIT
            : fault === 'dirty-at-end' && runs === 4
              ? ' M source.ts'
              : '',
      }),
      tool(args) {
        if (args.includes('list-units') && args.includes('xiso*') && fault === 'busy')
          return { status: 0, stdout: 'xiso123456.slice' };
        if (args[0] === 'build') {
          builds++;
          return { status: 0, stdout: fault === 'new-image' && builds === 2 ? other : FAKE_IMAGE };
        }
        if (args[0] !== 'image' || !args.at(-1)?.endsWith('worker:series')) return;
        expect(host.host.has(lock)).toBe(true);
        expect(args.at(-1)).toEndWith('xiso000001-worker:series');
        if (args[1] === 'ls') return { status: fault === 'listing-failed' ? 1 : 0, stdout: tag };
        if (args[1] === 'tag') {
          expect(tag).toBe('');
          tag = args[2]!;
          // Another run created the tag for the same image. We never acquired it.
          if (fault === 'tag-not-created') return { status: 1, stdout: '' };
          added++;
          return { status: 0, stdout: '' };
        }
        if (args[1] === 'rm') {
          removed++;
          expect(tag).toBe(FAKE_IMAGE);
          if (fault === 'rm-failed') return { status: 1, stdout: '' };
          if (fault !== 'still-here') tag = '';
          return { status: 0, stdout: '' };
        }
        throw new Error('unexpected image command');
      },
      supervisor(cmd) {
        runs++;
        expect(host.host.has(lock)).toBe(true);
        if (fault === 'tag-replaced') tag = other;
        if (fault === 'probe-failed') return 1;
        const last = cmd.at(-1)!;
        if (runs <= 3) {
          const payload = runs === 1 ? 'test' : runs === 2 ? 'echo' : 'synthetic';
          if (runs > 1) expect(last).toBe(payload);
          const output = runs === 1 ? last : cmd.at(-3)!;
          writeFileSync(output, JSON.stringify(probeReport(payload).cases));
          return 0;
        }
        const read = readStudyConfig(last);
        if (!read.ok) throw new Error(read.reason);
        const cfg = read.value;
        const evidence = studyEvidence();
        evidence.pins = cfg.pins;
        for (const part of evidence.parts as Array<Record<string, unknown>>) part.pins = cfg.pins;
        if (fault === 'missing-proof') evidence.parts = [];
        writeFileSync(cfg.outputs.evidence, JSON.stringify(evidence));
        writeFileSync(
          cfg.outputs.results,
          JSON.stringify(cfg.cases.map((id) => ({ case: id, pass: true })))
        );
        return 0;
      },
    });
    host.port.randomSuffix = () => String(++suffix).padStart(6, '0');
    let studyError: unknown;
    const write = host.port.writeFile;
    host.port.writeFile = (file, text) => {
      if (file.endsWith('/report.json')) {
        const report = JSON.parse(text);
        if (fault?.startsWith('pin-' + runs + '-')) {
          report.pins[fault.slice(6)] = 'f'.repeat(64);
          text = JSON.stringify(report);
        }
        if (report.kind === 'limits') studyError = report.error;
      }
      write(file, text);
    };
    if (fault === 'lock') host.host.set(lock, 'held');
    const status = await qualify(args, host.port, host.port.buildBundles);
    if (fault === 'rm-failed' || fault === 'still-here') expect(studyError).toBe('series-cleanup');
    if (fault?.startsWith('pin-')) expect(studyError).toBe('series-probe-build');
    if (fault === 'dirty-at-end') expect(studyError).toBe('revision-changed');
    expect(host.host.has(lock)).toBe(fault === 'lock');
    expect(existsSync(join(first, 'series-client'))).toBe(false);
    return {
      status,
      runs,
      added,
      removed,
      tag,
      accepted:
        JSON.parse(host.printed.at(-1)?.startsWith('{') ? host.printed.at(-1)! : '{}').accepted ===
        true,
    };
  } finally {
    rmSync(root, { recursive: true, force: true });
  }
}

test('the three probes and the study share an image and a revision through final acceptance', async () => {
  expect(await series()).toEqual({
    status: 0,
    runs: 4,
    added: 1,
    removed: 1,
    tag: '',
    accepted: true,
  });
});

test('a failed tag creation cannot authorize removal even if the image matches', async () => {
  expect(await series('tag-not-created')).toEqual({
    status: 1,
    runs: 0,
    added: 0,
    removed: 0,
    tag: FAKE_IMAGE,
    accepted: false,
  });
});

for (const n of [1, 2, 3] as const) {
  for (const pin of ['gateBundleSha256', 'payloadBundleSha256'] as const) {
    test(`probe ${n} must quote the ${pin} of this build`, async () => {
      const result = await series(`pin-${n}-${pin}`);
      expect(result).toMatchObject({ status: 1, accepted: false, tag: '', removed: 1 });
    });
  }
}

for (const fault of [
  'busy',
  'lock',
  'preflight',
  'subset',
  'image-in-use',
  'listing-failed',
] as const) {
  test(`no job, new tag or image removal on ${fault}`, async () => {
    const result = await series(fault);
    expect(result.status).not.toBe(0);
    expect(result).toMatchObject({ runs: 0, added: 0, removed: 0, accepted: false });
    expect(result.tag).toBe(fault === 'image-in-use' ? other : '');
  });
}

for (const fault of [
  'probe-failed',
  'new-image',
  'tag-replaced',
  'rm-failed',
  'still-here',
  'changed-revision',
  'dirty-at-end',
  'missing-proof',
] as const) {
  test(`the series refuses ${fault} and releases only its own image`, async () => {
    const result = await series(fault);
    expect(result.status).toBe(1);
    expect(result.accepted).toBe(false);
    expect(result.runs).toBe(
      ['rm-failed', 'still-here', 'dirty-at-end', 'missing-proof'].includes(fault) ? 4 : 1
    );
    expect(result.removed).toBe(fault === 'tag-replaced' ? 0 : 1);
    expect(result.tag).toBe(
      fault === 'tag-replaced'
        ? other
        : fault === 'rm-failed' || fault === 'still-here'
          ? FAKE_IMAGE
          : ''
    );
  });
}
