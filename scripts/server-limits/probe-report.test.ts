// The launcher fields of the task 1.3 probe reports (server-workbook-calculation task 1.4). The
// acceptance check recomputes each probe verdict and must also refuse a report whose launcher
// fields contradict a pass: a store left behind, an error, unread results, a check that disagrees
// with the rows, a false host guard, a malformed pin or an unclean reap field.
//
// The first block builds real `report.json` objects with `runHost` and `probePlan` over the fake
// host of `fake-host.ts`: test doubles only, with no process, unit, container or host file. The
// second block changes one field of a passing report each.
import { afterAll, describe, expect, test } from 'bun:test';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { fakeHost } from '../server-isolation/fake-host';
import { runHost } from '../server-isolation/host-run';
import { probePlan } from '../server-isolation/live-probe';
import { checkEvidence } from './evidence';
import { cleanReap, context, probeReads, probeReport, validEvidence } from './fixtures';

type Rec = Record<string, any>;
type Payload = 'test' | 'echo' | 'synthetic';
const PAYLOADS: readonly Payload[] = ['test', 'echo', 'synthetic'];
const root = mkdtempSync(join(tmpdir(), 'server-limits-probe-'));
afterAll(() => rmSync(root, { recursive: true, force: true }));

/** One launcher report over the fake host. `leak`: the resident probe leaves its store. */
async function launched(payload: Payload, leak: boolean): Promise<{ rc: number; report: Rec }> {
  const rows = (probeReport(payload) as Rec).cases;
  const host = fakeHost({
    root: join(root, `${payload}-${String(leak)}`),
    bundles: ['gate', 'payload', payload === 'test' ? 'probe-supervisor' : 'probe-resident'],
    supervisor: (args) => {
      const files = args.slice(args.indexOf('--') + 1);
      writeFileSync(files[payload === 'test' ? 3 : 4]!, JSON.stringify(rows));
      if (leak) writeFileSync(files[3]!, 'x');
      return 0;
    },
  });
  const rc = await runHost(
    probePlan({ payload, seccomp: '/pin/profile.json', seccompSha256: 'a'.repeat(64) }),
    host.port
  );
  return { rc, report: JSON.parse(host.printed.at(-1)!) as Rec };
}

/** The evidence check with `report` in place of the fixture report of its payload. */
function verdict(report: Rec) {
  const reads = probeReads();
  const pins = report.pins as Rec | undefined;
  const ctx = context({ expectedCommit: pins?.commit ?? null, probeReports: reads });
  for (const r of reads) if (r.ok && pins !== undefined) (r.value as Rec).pins = { ...pins };
  const i = PAYLOADS.indexOf(report.payload as Payload);
  reads[i] = { ok: true, value: report };
  const e = validEvidence();
  if (pins !== undefined) e.pins = { ...pins };
  return checkEvidence(e, ctx);
}

describe('probe reports from the launcher over the fake host', () => {
  for (const payload of PAYLOADS) {
    test(`${payload}: a clean run is accepted`, async () => {
      const { rc, report } = await launched(payload, false);
      expect(rc).toBe(0);
      expect(verdict(report).gaps).toEqual([]);
    });
  }

  for (const payload of ['echo', 'synthetic'] as const) {
    test(`${payload}: a store left behind fails, as the launcher says`, async () => {
      const { rc, report } = await launched(payload, true);
      // The launcher refused the run, while every row and the reap still look clean.
      expect([rc, report.storeRemoved, report.check?.ok, report.reap?.clean]).toEqual([
        1,
        false,
        true,
        true,
      ]);
      const v = verdict(report);
      expect(v.accepted).toBe(false);
      expect(v.gaps).toEqual([{ code: 'probe-failed', field: `${payload}.storeRemoved` }]);
      expect(v.probes).toEqual({ read: 3, passed: 2 });
    });
  }
});

describe('a probe report that contradicts its pass', () => {
  const controls: [string, (r: Rec) => void, string][] = [
    ['store kept', (r) => (r.storeRemoved = false), 'storeRemoved'],
    ['store unknown', (r) => delete r.storeRemoved, 'storeRemoved'],
    ['error', (r) => (r.error = 'bundle missing'), 'error'],
    ['results unread', (r) => (r.results = 'missing'), 'results'],
    ['namespace', (r) => (r.namespace = 'in-use'), 'namespace'],
    ['guard false', (r) => (r.guards.socket = false), 'guards'],
    ['guard missing', (r) => delete r.guards.delegated, 'guards'],
    ['guard extra', (r) => (r.guards.tools = true), 'guards'],
    ['guards absent', (r) => delete r.guards, 'guards'],
    ['check refused', (r) => (r.check.ok = false), 'check'],
    ['check reason', (r) => (r.check.reason = 'case-failed'), 'check'],
    ['check count', (r) => (r.check.passed -= 1), 'check'],
    ['check absent', (r) => (r.check = null), 'check'],
    ['top count', (r) => (r.passed -= 1), 'check'],
    ['total', (r) => (r.total += 1), 'check'],
    ['exit', (r) => (r.supervisorExit = null), 'supervisorExit'],
    ['pin malformed', (r) => (r.pins.gateBundleSha256 = 'x'), 'pins.gateBundleSha256'],
    ['reap clean only', (r) => (r.reap = { clean: true }), 'reap.cgroupGone'],
    ['cgroup left', (r) => (r.reap.cgroupGone = false), 'reap.cgroupGone'],
    ['units left', (r) => (r.reap.unitsLeft = true), 'reap.unitsLeft'],
    ['containers left', (r) => (r.reap.containersLeft = true), 'reap.containersLeft'],
    ['image left', (r) => (r.reap.imageLeft = true), 'reap.imageLeft'],
    ['transient unread', (r) => (r.reap.transientLeft = -1), 'reap.transientLeft'],
    ['removed count', (r) => (r.reap.removedContainers = '1'), 'reap.removedContainers'],
    ['siblings', (r) => (r.reap.siblings = { u: cleanReap() }), 'reap.siblings'],
  ];
  for (const payload of PAYLOADS) {
    for (const [name, change, field] of controls) {
      test(`${payload}: ${name}`, () => {
        const reads = probeReads();
        const report = structuredClone(probeReport(payload)) as Rec;
        change(report);
        reads[PAYLOADS.indexOf(payload)] = { ok: true, value: report };
        const v = checkEvidence(validEvidence(), context({ probeReports: reads }));
        expect(v.accepted).toBe(false);
        expect(v.gaps).toContainEqual({ code: 'probe-failed', field: `${payload}.${field}` });
        expect(v.probes.passed).toBe(2);
      });
    }
  }

  test('a check that claims a pass over a failed row is recomputed', () => {
    const reads = probeReads();
    const report = structuredClone(probeReport('echo')) as Rec;
    report.cases[0].pass = false;
    reads[1] = { ok: true, value: report };
    const v = checkEvidence(validEvidence(), context({ probeReports: reads }));
    expect(v.gaps).toEqual([{ code: 'probe-failed', field: 'echo.case-failed' }]);
  });
});
