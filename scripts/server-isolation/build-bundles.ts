#!/usr/bin/env bun
// Build the trusted worker bundles of the Linux executor (server-workbook-calculation, task 1.3):
// `gate.mjs` (the worker entry), `payload.mjs` (one trusted payload) and, with `--probe`, the
// live probe supervisor of that payload: `probe-supervisor.mjs` for `test`, `probe-resident.mjs`
// for `echo` and `synthetic`. Each is one Node.js ESM file that imports only Node.js built-ins.
// The script prints the SHA-256 of each file; pin those in the executor configuration.
//
//   bun scripts/server-isolation/build-bundles.ts <out-dir> [--payload test|echo|synthetic] [--probe] [--test-meter]
//   bun scripts/server-isolation/build-bundles.ts <out-dir> --study <kind>
//
// `--study` names one available kind of the fixed table `STUDY_KINDS` (`study-envelope.ts`). It
// builds `gate.mjs`, the kind's `payload.mjs` and its supervisor entry `study.mjs`, with the
// kind's meter switch. It takes no other option.
//
// `--payload` names one entry of a fixed table of trusted sources in this repository. It takes
// no path: a name outside the table is refused. The default is `test`. The output directory must
// not exist. Put it under the ignored `local/` directory.
//
// `--test-meter` is a test-only build switch. It defines `__XLSX_TEST_METER__` as `true`, which
// keeps the worker meter in the gate and the meter receiver in the executor. Without it the
// define is `false`, and syntax minification removes that code from every bundle. Never pin a
// metered gate for untrusted work.
import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, readFileSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { type StudyKind, availableKind, isStudyKind } from './study-envelope';

const root = resolve(dirname(fileURLToPath(import.meta.url)), '../..');
const iso = join(root, 'packages/server/src/isolation');
const banner = `/*!\n${readFileSync(join(root, 'packages/server/license-header.txt'), 'utf8').trim()}\n*/`;

/** The trusted payload sources, by fixed name. Paths are relative to the repository root. */
export const TRUSTED_PAYLOADS = Object.freeze({
  test: 'packages/server/src/isolation/test-payload.ts',
  echo: 'packages/server/src/supervisor/payload-echo.ts',
  synthetic: 'scripts/server-isolation/payload-synthetic.ts',
} as const);
export type TrustedPayload = keyof typeof TRUSTED_PAYLOADS;
export const DEFAULT_PAYLOAD: TrustedPayload = 'test';

/** The live probe supervisor of each payload: its bundle name and its source. */
export const PROBE_ENTRIES = Object.freeze({
  test: Object.freeze({
    name: 'probe-supervisor',
    source: 'scripts/server-isolation/probe-supervisor.ts',
  }),
  echo: Object.freeze({
    name: 'probe-resident',
    source: 'scripts/server-isolation/probe-resident.ts',
  }),
  synthetic: Object.freeze({
    name: 'probe-resident',
    source: 'scripts/server-isolation/probe-resident.ts',
  }),
} as const);
export type ProbeBundleName = (typeof PROBE_ENTRIES)[TrustedPayload]['name'];

export const isTrustedPayload = (name: unknown): name is TrustedPayload =>
  typeof name === 'string' && Object.prototype.hasOwnProperty.call(TRUSTED_PAYLOADS, name);

export interface BuildOptions {
  readonly probe: boolean;
  readonly payload: TrustedPayload;
  /** Test-only: keep the worker meter. Default false. */
  readonly testMeter?: boolean;
}

/** The compile-time switch of the test-only worker meter. */
export const METER_DEFINE = '__XLSX_TEST_METER__';

const USAGE =
  'usage: bun scripts/server-isolation/build-bundles.ts <out-dir> [--payload test|echo|synthetic] [--probe] [--test-meter] | <out-dir> --study <kind>';

/** Parse the command line strictly. Any unknown or repeated argument is refused. */
export function parseBuildArgs(
  argv: readonly string[]
): { ok: true; outDir: string; options: BuildOptions } | { ok: false; reason: string } {
  const [outDir, ...rest] = argv;
  if (!outDir || outDir.startsWith('--')) return { ok: false, reason: USAGE };
  let probe: boolean | null = null;
  let testMeter: boolean | null = null;
  let payload: TrustedPayload | null = null;
  for (let i = 0; i < rest.length; i++) {
    const arg = rest[i];
    if (arg === '--probe' && probe === null) probe = true;
    else if (arg === '--test-meter' && testMeter === null) testMeter = true;
    else if (arg === '--payload' && payload === null) {
      const name = rest[++i];
      if (!isTrustedPayload(name)) return { ok: false, reason: 'payload-unknown' };
      payload = name;
    } else return { ok: false, reason: USAGE };
  }
  return {
    ok: true,
    outDir,
    options: {
      probe: probe ?? false,
      payload: payload ?? DEFAULT_PAYLOAD,
      testMeter: testMeter ?? false,
    },
  };
}

/**
 * Parse `<out-dir> --study <kind>` strictly. Null means the command line is no study build, so the
 * payload form applies. A study build takes no other option.
 */
export function parseStudyBuildArgs(
  argv: readonly string[]
): { ok: true; outDir: string; study: StudyKind } | { ok: false; reason: string } | null {
  const [outDir, ...rest] = argv;
  if (!argv.includes('--study')) return null;
  if (!outDir || outDir.startsWith('--') || rest.length !== 2 || rest[0] !== '--study')
    return { ok: false, reason: USAGE };
  const kind = rest[1];
  if (!isStudyKind(kind)) return { ok: false, reason: 'study-unknown' };
  if (availableKind(kind) === null) return { ok: false, reason: 'study-unavailable' };
  return { ok: true, outDir, study: kind };
}

export interface BuiltBundle {
  readonly file: string;
  readonly sha256: string;
  readonly bytes: number;
}

export async function buildBundles(
  outDir: string,
  options: BuildOptions = { probe: false, payload: DEFAULT_PAYLOAD }
): Promise<Record<string, BuiltBundle>> {
  if (!isTrustedPayload(options.payload)) throw new Error('payload-unknown');
  const entry =
    options.testMeter === true && options.payload !== 'test'
      ? `scripts/server-diagnostics/measured-${options.payload}.ts`
      : TRUSTED_PAYLOADS[options.payload];
  const payloadSource = join(root, entry);
  if (!existsSync(payloadSource)) throw new Error(`payload source missing: ${options.payload}`);
  const probe = PROBE_ENTRIES[options.payload];
  const probeSource = join(root, probe.source);
  if (options.probe && !existsSync(probeSource))
    throw new Error(`probe source missing: ${probe.name}`);
  const entries: [string, string][] = [
    ['gate', join(iso, 'gate-main.ts')],
    ['payload', payloadSource],
  ];
  if (options.probe) entries.push([probe.name, probeSource]);
  return buildEntries(outDir, entries, options.testMeter === true);
}

/**
 * Build the bundles of one available study kind: `gate`, the kind's `payload` and its supervisor
 * entry `study`. A missing source refuses the build before the output directory exists.
 */
export async function buildStudyBundles(
  outDir: string,
  kind: StudyKind
): Promise<Record<'gate' | 'payload' | 'study', BuiltBundle>> {
  const spec = isStudyKind(kind) ? availableKind(kind) : null;
  if (spec === null) throw new Error('study-unavailable');
  for (const source of [spec.payload, spec.supervisor])
    if (!existsSync(join(root, source))) throw new Error(`study source missing: ${kind}`);
  const out = await buildEntries(
    outDir,
    [
      ['gate', join(iso, 'gate-main.ts')],
      ['payload', join(root, spec.payload)],
      ['study', join(root, spec.supervisor)],
    ],
    spec.testMeter
  );
  return { gate: out.gate, payload: out.payload, study: out.study };
}

async function buildEntries(
  outDir: string,
  entries: readonly (readonly [string, string])[],
  testMeter: boolean
): Promise<Record<string, BuiltBundle>> {
  if (existsSync(outDir)) throw new Error('The output directory exists. Choose a new one.');
  mkdirSync(outDir, { recursive: true, mode: 0o700 });
  const out: Record<string, BuiltBundle> = {};
  for (const [name, entry] of entries) {
    const r = await Bun.build({
      entrypoints: [entry],
      target: 'node',
      // Use the portable entry for synchronous ZIP operations. The runtime entry also
      // loads a thread API through a dynamic module loader. Neither belongs in a payload.
      plugins: [
        {
          name: 'portable-zip',
          setup(builder) {
            builder.onResolve({ filter: /^fflate$/ }, () => ({
              path: Bun.resolveSync('fflate/browser', join(root, 'packages/ooxml-core')),
            }));
          },
        },
      ],
      format: 'esm',
      // Syntax minification folds the meter switch and removes the dead code. Names and layout
      // stay readable.
      minify: { syntax: true, whitespace: false, identifiers: false },
      define: { [METER_DEFINE]: testMeter ? 'true' : 'false' },
      sourcemap: 'none',
      banner,
      naming: `${name}.mjs`,
      outdir: outDir,
    });
    if (!r.success) throw new Error(`build failed: ${name}`);
    const file = join(outDir, `${name}.mjs`);
    const bytes = readFileSync(file);
    // A bundle may import Node.js built-ins only. Anything else would be loaded from outside.
    const imports = [
      ...bytes
        .toString('utf8')
        .matchAll(/(?:^|[;\s])(?:import|export)\s[^'"]*?from\s*['"]([^'"]+)['"]/gm),
    ].map((m) => m[1]);
    const dynamic = [...bytes.toString('utf8').matchAll(/\bimport\(\s*['"]([^'"]+)['"]\s*\)/g)].map(
      (m) => m[1]
    );
    for (const spec of [...imports, ...dynamic]) {
      if (!spec.startsWith('node:'))
        throw new Error(`bundle ${name} imports a module that is not built in`);
    }
    if (name === 'payload') {
      // The gate calls `run`. A payload without it would only fail inside a worker.
      const mod = (await import(file)) as { run?: unknown };
      if (typeof mod.run !== 'function') throw new Error('payload bundle exports no run function');
    }
    out[name] = {
      file,
      sha256: createHash('sha256').update(bytes).digest('hex'),
      bytes: bytes.length,
    };
  }
  return out;
}

if (import.meta.main) {
  const argv = process.argv.slice(2);
  const parsed = parseStudyBuildArgs(argv) ?? parseBuildArgs(argv);
  if (!parsed.ok) {
    console.error(parsed.reason === USAGE ? USAGE : `refused: ${parsed.reason}\n${USAGE}`);
    process.exit(2);
  }
  const built =
    'study' in parsed
      ? await buildStudyBundles(resolve(parsed.outDir), parsed.study)
      : await buildBundles(resolve(parsed.outDir), parsed.options);
  const kind =
    'study' in parsed
      ? { studyKind: parsed.study, testMeter: availableKind(parsed.study)?.testMeter === true }
      : { payloadKind: parsed.options.payload, testMeter: parsed.options.testMeter === true };
  console.log(
    JSON.stringify(
      {
        ...kind,
        ...Object.fromEntries(
          Object.entries(built).map(([k, v]) => [k, { sha256: v.sha256, bytes: v.bytes }])
        ),
      },
      null,
      1
    )
  );
}
