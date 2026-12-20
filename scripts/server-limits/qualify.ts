#!/usr/bin/env bun
// Run the three isolation probes and the limits study against one image (server-workbook-calculation
// tasks 1.3 and 1.4). Only the fixed synthetic programs in these two launchers can run.
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import {
  buildBundles,
  buildStudyBundles,
  type TrustedPayload,
} from '../server-isolation/build-bundles';
import {
  type HostPort,
  type HostRunPlan,
  type RunContext,
  type RunTool,
  cleanRevision,
  hostInput,
  hostRunTool,
  listedAbsent,
  nodeHostPort,
  ownedImageListing,
  runHost,
} from '../server-isolation/host-run';
import { probePlan } from '../server-isolation/live-probe';
import { stageImage } from '../server-isolation/stage-image';
import {
  parseStudyArgs,
  preflightStudy,
  studyGuards,
  studyPlan,
  withStudyLock,
} from '../server-isolation/study';
import {
  MAX_EVIDENCE_BYTES,
  MAX_PROBE_REPORT_BYTES,
  checkEvidence,
  readBoundedJson,
} from './evidence';
import { runMerge } from './merge';
import { type JsonRead, own, rec } from './json';
import { buildReport, runControls } from './run';
import { runSynthetic } from './synthetic';

const PROBES = ['test', 'echo', 'synthetic'] as const;
const USAGE =
  'usage: bun scripts/server-limits/qualify.ts --seccomp <file> --seccomp-sha256 <hex> --profile-sha256 <hex>';

/**
 * Some builders discard their cache with the last image tag. Rebuilding the same files can then
 * give a different image ID. Keep one extra tag while the four launchers each build, measure and
 * remove their own tag. Every launcher must still produce exactly the first image ID.
 */
class SeriesImage {
  #holder: { run: RunTool; tag: string; id: string; dir: string; port: HostPort } | undefined;

  bind(ctx: RunContext, port: HostPort, plan: HostRunPlan) {
    const id = ctx.input.imageId;
    if (!/^sha256:[0-9a-f]{64}$/.test(id)) throw new Error('image-id');
    if (this.#holder) {
      if (this.#holder.id !== id || !this.#matches(this.#holder.run, this.#holder.tag, id))
        throw new Error('image-changed');
      return;
    }
    const tag = ctx.ns + '-worker:series';
    if (!/^xiso[a-z0-9]{6}-worker:series$/.test(tag)) throw new Error('series-namespace');
    const dir = join(ctx.work, 'series-client');
    const input = hostInput(ctx.ns, ctx.uid, ctx.work, port.which('docker'), plan.seccomp);
    const run = hostRunTool(port, input, dir);
    port.mkdir(dir, false);
    try {
      if (!listedAbsent(run('container', ownedImageListing(tag)))) throw new Error('series-in-use');
      if (run('container', ['image', 'tag', id, tag]).status !== 0) throw new Error('series-image');
      this.#holder = { run, tag, id, dir, port };
      if (!this.#matches(run, tag, id)) throw new Error('series-image');
    } finally {
      if (!this.#holder) port.remove(dir);
    }
  }

  #matches(run: RunTool, tag: string, id: string) {
    const listing = run('container', ownedImageListing(tag));
    return listing.status === 0 && listing.stdout.trim() === id;
  }

  /** A failed or contradictory listing cannot authorize removal or prove cleanup. */
  release() {
    if (!this.#holder) return true;
    const { run, tag, id, dir, port } = this.#holder;
    this.#holder = undefined;
    try {
      if (!this.#matches(run, tag, id)) return false;
      if (run('container', ['image', 'rm', tag]).status !== 0) return false;
      if (!listedAbsent(run('container', ownedImageListing(tag)))) return false;
      return true;
    } finally {
      port.remove(dir);
    }
  }
}

interface RunProof {
  readonly work: string;
  readonly gate: string;
  readonly payload: string;
}

// Each payload has a different bundle. Compare it with the file this launcher built,
// in addition to the revision and runtime pins that the four launches share.
function matchesBuild(run: RunProof, read: JsonRead): boolean {
  if (!read.ok) return false;
  const pins = rec(own(rec(read.value), 'pins'));
  return (
    own(pins, 'gateBundleSha256') === run.gate && own(pins, 'payloadBundleSha256') === run.payload
  );
}

function probeReports(runs: readonly RunProof[]) {
  const reports = runs
    .slice(0, PROBES.length)
    .map(({ work }) => readBoundedJson(join(work, 'report.json'), MAX_PROBE_REPORT_BYTES));
  return reports.length === PROBES.length &&
    reports.every((read, i) => matchesBuild(runs[i]!, read))
    ? reports
    : null;
}

function accept(port: HostPort, commit: string, runs: readonly RunProof[]) {
  const last = runs[PROBES.length];
  if (runs.length !== PROBES.length + 1 || !last) return null;
  const study = last.work;
  const probes = probeReports(runs);
  if (!probes) return null;
  const out = join(study, 'merged.json');
  const merged = runMerge({
    ok: true,
    mode: 'study',
    study: join(study, 'evidence.json'),
    report: join(study, 'report.json'),
    out,
  });
  if (merged.code !== 0) {
    port.print(merged.output);
    return null;
  }
  const input = readBoundedJson(out, MAX_EVIDENCE_BYTES);
  if (!matchesBuild(last, input)) return null;
  const final = cleanRevision(port);
  return checkEvidence(input.ok ? input.value : null, {
    expectedCommit: commit,
    treeDirty: !final.ok || final.commit !== commit,
    probeReports: probes,
  });
}

type BuildProbe = (out: string, payload: TrustedPayload) => ReturnType<HostPort['buildBundles']>;
const buildProbe: BuildProbe = (out, payload) =>
  buildBundles(out, { probe: true, payload, testMeter: payload !== 'test' });

export async function qualify(
  argv: readonly string[],
  port: HostPort,
  build: BuildProbe = buildProbe
): Promise<number> {
  const parsed = parseStudyArgs(['--kind', 'limits', ...argv]);
  if (!parsed.ok || parsed.value.cases.length !== 0) {
    port.print(USAGE);
    return 2;
  }
  const args = parsed.value;
  const pre = await preflightStudy(args, port);
  if (!pre.ok) {
    port.print(JSON.stringify({ refused: pre.reason }));
    return 5;
  }
  const { commit } = pre.value;
  return withStudyLock(port, async () => {
    const image = new SeriesImage();
    const runs: RunProof[] = [];
    const launch = async (plan: HostRunPlan, host: HostPort) => {
      return runHost(
        {
          ...plan,
          guards(p) {
            const all = studyGuards(p);
            // Keep the six-field probe report contract. A failed idle check always defers
            // before a probe can start, and the limits study records all seven checks.
            if (plan.prefix === 'xiso' && all.idle === true) delete all.idle;
            return all;
          },
          verifyFresh: true,
          async afterEnvelope(ctx, h, report) {
            if (ctx.commit !== commit) throw new Error('revision-changed');
            await plan.afterEnvelope?.(ctx, h, report);
            image.bind(ctx, h, plan);
            runs.push({
              work: ctx.work,
              gate: ctx.built.gate.sha256,
              payload: ctx.built.payload.sha256,
            });
          },
          collect(ctx, status, h, report) {
            const ok = plan.collect(ctx, status, h, report);
            if (plan.prefix === 'xstu') {
              // Finish the series before runHost seals the final report. A separate merge
              // must also see any failure to remove the tag or to verify the probe builds.
              if (!image.release()) throw new Error('series-cleanup');
              if (!probeReports(runs)) throw new Error('series-probe-build');
              const end = cleanRevision(h);
              if (!end.ok || end.commit !== commit) throw new Error('revision-changed');
            }
            return ok;
          },
        },
        host
      );
    };
    let code = 0;
    try {
      for (const payload of PROBES) {
        const plan = probePlan({
          seccomp: args.seccomp,
          seccompSha256: args.seccompSha256,
          payload,
        });
        code = await launch(plan, {
          ...port,
          buildBundles: (out) => build(out, payload),
        });
        if (code !== 0) break;
      }
      if (code === 0) code = await launch(studyPlan(args, pre.value), port);
    } finally {
      if (!image.release()) {
        port.print(JSON.stringify({ accepted: false, reason: 'series-cleanup' }));
        code = 1;
      }
    }
    if (code !== 0) return code;
    const synthetic = await runSynthetic();
    const controls = await runControls();
    const report = buildReport('accept', synthetic, controls, accept(port, commit, runs));
    port.print(JSON.stringify(report));
    return report.accepted && report.pass ? 0 : 1;
  });
}

if (import.meta.main) {
  const root = resolve(dirname(fileURLToPath(import.meta.url)), '../..');
  const port = nodeHostPort(root, {
    build: (out) => buildStudyBundles(out, 'limits'),
    stage: (node, out) => {
      stageImage(node, out);
    },
  });
  process.exit(await qualify(process.argv.slice(2), port));
}
