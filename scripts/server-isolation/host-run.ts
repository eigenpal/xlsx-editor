// The guarded host executor of the development-only live runs (server-workbook-calculation,
// tasks 1.3 and 1.4; workbook-formulas task 7.1). The task 1.3 probe and the synthetic studies
// share it. ECMA-376 is silent on server resources: design section 6, "Resource limits and
// failure containment", makes them project decisions.
//
// One run:
// 1. refuses a busy or small host (`hostGuards`) before it changes anything;
// 2. takes a fresh namespace `<prefix><6 letters or digits>` and a new work directory under the
//    ignored `local/triage/server-isolation/`, and proves that the image tag of the namespace is
//    absent, so the reap can never remove an image that the run did not build;
// 3. builds the pinned bundles and the worker image of this run;
// 4. starts the design section 6 envelope: `<ns>.slice` and `<ns>-work.slice`;
// 5. runs the supervisor entry in `<ns>-sup.scope` with a timeout;
// 6. always reaps: kills the namespace group, removes only containers with the namespace label
//    and name, stops only `<ns>.slice`, removes only its image and its work files, and verifies
//    each. It never touches another unit, container or image.
//
// Every host effect goes through `HostPort`. `nodeHostPort` is the real host; a test supplies a
// fake, so the pure tests start no process, unit or container.
import { execFileSync, spawnSync } from 'node:child_process';
import { randomBytes } from 'node:crypto';
import {
  closeSync,
  existsSync,
  mkdirSync,
  openSync,
  readFileSync,
  readdirSync,
  rmSync,
  writeFileSync,
} from 'node:fs';
import { cpus, loadavg } from 'node:os';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import type { LinuxExecutorConfigInput } from '../../packages/server/src/isolation/config';
import { validateExecutorConfig } from '../../packages/server/src/isolation/config';
import {
  type HostTool,
  hostCommand,
  toolEnvironment,
  toolPath,
} from '../../packages/server/src/isolation/host';
import { NAMESPACE_LABEL, workerOrdinal } from '../../packages/server/src/isolation/naming';
import type { BuiltBundle } from './build-bundles';
import { DESIGN_ENVELOPE } from './study-envelope';
import { IMAGE_EPOCH } from './stage-image';

const GiB = 1024 ** 3;

export interface ToolResult {
  readonly status: number | null;
  readonly stdout: string;
}

/** Every host effect of a guarded run. */
export interface HostPort {
  /** The repository root. */
  readonly root: string;
  uid(): number;
  /** The absolute path of a tool on PATH. Throws when it is absent. */
  which(tool: string): string;
  /** The text of a host file. Throws when it is absent. */
  readText(path: string): string;
  exists(path: string): boolean;
  /** Create a directory, mode 0700. */
  mkdir(path: string, recursive: boolean): void;
  /** Remove a file or a directory tree. A link is removed, never followed. */
  remove(path: string): void;
  /** Write a file, mode 0600. */
  writeFile(path: string, text: string): void;
  listDir(path: string): string[];
  load(): { readonly load1: number; readonly cpus: number };
  nodeVersion(): string;
  /** Wait between kernel readings while the run groups start. */
  delay(ms: number): Promise<void>;
  /** Six random lowercase letters or digits. */
  randomSuffix(): string;
  /** Run one configured tool with a fixed environment and a bounded output. */
  tool(
    path: string,
    args: readonly string[],
    env: Record<string, string>,
    timeoutMs: number
  ): ToolResult;
  /** Run `systemd-run` for the supervisor scope. */
  supervisor(
    args: readonly string[],
    env: Record<string, string>,
    timeoutMs: number,
    quiet: boolean
  ): { readonly status: number | null };
  /** Run git in the repository root. */
  git(args: readonly string[]): ToolResult;
  /** Import a module of this repository by its fixed relative path. */
  importModule(relativePath: string): Promise<unknown>;
  buildBundles(outDir: string): Promise<Record<string, BuiltBundle>>;
  stageImage(node: string, outDir: string): void;
  /** Create the lock file exclusively, mode 0600. False when it exists. */
  lock(path: string): boolean;
  unlock(path: string): void;
  print(text: string): void;
}

/** The real host. `build` and `stage` are the build steps of the run. */
export function nodeHostPort(
  root: string,
  steps: {
    readonly build: (outDir: string) => Promise<Record<string, BuiltBundle>>;
    readonly stage: (node: string, outDir: string) => void;
  }
): HostPort {
  return {
    root,
    uid: () => process.getuid?.() ?? -1,
    which: (tool) => execFileSync('/usr/bin/which', [tool], { encoding: 'utf8' }).trim(),
    readText: (path) => readFileSync(path, 'utf8'),
    exists: (path) => existsSync(path),
    mkdir: (path, recursive) => mkdirSync(path, { recursive, mode: 0o700 }),
    remove: (path) => rmSync(path, { recursive: true, force: true }),
    writeFile: (path, text) => writeFileSync(path, text, { mode: 0o600 }),
    listDir: (path) => readdirSync(path),
    load: () => ({ load1: loadavg()[0], cpus: cpus().length }),
    nodeVersion: () => execFileSync('node', ['--version'], { encoding: 'utf8' }).trim(),
    delay: (ms) => new Promise((resolve) => setTimeout(resolve, ms)),
    randomSuffix: () =>
      randomBytes(6)
        .toString('hex')
        .replace(/[^a-z0-9]/g, '')
        .slice(0, 6),
    tool: (path, args, env, timeout) => {
      const r = spawnSync(path, [...args], {
        env: { ...env },
        encoding: 'utf8',
        timeout,
        maxBuffer: 4 * 1024 * 1024,
      });
      return { status: r.status, stdout: String(r.stdout ?? '') };
    },
    supervisor: (args, env, timeout, quiet) => {
      const r = quiet
        ? spawnSync('/usr/bin/systemd-run', [...args], { stdio: 'ignore', timeout, env })
        : spawnSync('/usr/bin/systemd-run', [...args], { encoding: 'utf8', timeout, env });
      return { status: r.status };
    },
    git: (args) => {
      const r = spawnSync('git', [...args], {
        cwd: root,
        encoding: 'utf8',
        timeout: 30_000,
        maxBuffer: 1024 * 1024,
        env: { PATH: process.env.PATH ?? '/usr/bin:/bin', GIT_OPTIONAL_LOCKS: '0' },
      });
      return { status: r.status, stdout: String(r.stdout ?? '') };
    },
    importModule: (relativePath) => import(pathToFileURL(join(root, relativePath)).href),
    buildBundles: steps.build,
    stageImage: steps.stage,
    // The lock directory must exist already: the lock never creates a directory. An exclusive
    // create refuses an existing file or link, so any failure means the lock is not held.
    lock: (path) => {
      try {
        closeSync(openSync(path, 'wx', 0o600));
        return true;
      } catch {
        return false;
      }
    },
    unlock: (path) => rmSync(path, { force: true }),
    print: (text) => console.log(text),
  };
}

export type Guards = Record<string, boolean>;

/**
 * Refuse a busy or small host: high load, CPU pressure, little memory, no Node.js 24, missing
 * delegation of the cpu, memory and pids controllers, or no rootless runtime socket. A guard that
 * cannot be read is false.
 */
export function hostGuards(port: HostPort): Guards {
  const read = <T>(fn: () => T, fallback: T): T => {
    try {
      return fn();
    } catch {
      return fallback;
    }
  };
  const uid = port.uid();
  const mem =
    read(() => Number(/MemAvailable:\s+(\d+)/.exec(port.readText('/proc/meminfo'))?.[1] ?? 0), 0) *
    1024;
  const pressure = read(
    () => Number(/some avg10=([\d.]+)/.exec(port.readText('/proc/pressure/cpu'))?.[1] ?? 100),
    100
  );
  const { load1, cpus: count } = port.load();
  return {
    load: load1 < count * 0.85,
    cpuPressure: pressure < 20,
    memory: mem >= 12 * GiB,
    node24: read(() => /^v24\./.test(port.nodeVersion()), false),
    delegated: read(
      () =>
        ['cpu', 'memory', 'pids'].every((c) =>
          port
            .readText(
              `/sys/fs/cgroup/user.slice/user-${uid}.slice/user@${uid}.service/cgroup.subtree_control`
            )
            .split(/\s+/)
            .includes(c)
        ),
      false
    ),
    socket: port.exists(`/run/user/${uid}/docker.sock`),
  };
}

export type RunTool = (tool: HostTool, args: string[], timeout?: number) => ToolResult;

/** Only a clean checkout can identify the source of a measurement. */
export function cleanRevision(
  port: HostPort
): { ok: true; commit: string } | { ok: false; reason: 'commit-unknown' | 'tree-dirty' } {
  const head = port.git(['rev-parse', '--verify', 'HEAD']);
  const commit = head.stdout.trim();
  if (head.status !== 0 || !/^[0-9a-f]{40}$/.test(commit))
    return { ok: false, reason: 'commit-unknown' };
  const status = port.git(['status', '--porcelain', '--untracked-files=normal']);
  if (status.status !== 0 || status.stdout.trim() !== '')
    return { ok: false, reason: 'tree-dirty' };
  return { ok: true, commit };
}

/** What a run knows after its bundles and image exist. */
export interface RunContext {
  /** A probe can diagnose a work in progress. Only pinned runs count for acceptance. */
  readonly commit: string | null;
  readonly ns: string;
  readonly uid: number;
  readonly work: string;
  readonly node: string;
  readonly input: LinuxExecutorConfigInput;
  readonly built: Record<string, BuiltBundle>;
  readonly run: RunTool;
}

/** The parts of one kind of guarded run. Code in this folder supplies them; no CLI does. */
export interface HostRunPlan {
  /** The namespace prefix and pattern. */
  readonly prefix: 'xiso' | 'xstu';
  readonly namespace: RegExp;
  /** Report fields that the run sets before it starts. */
  readonly label: Record<string, unknown>;
  /** The guards of this kind. A false guard defers the run with exit code 3. */
  readonly guards: (port: HostPort) => Guards;
  readonly seccomp: { readonly path: string; readonly sha256: string };
  /** The bundle names that the build must produce, besides `gate` and `payload`. */
  readonly supervisorBundle: string;
  /** After the envelope starts: check it. Throw to stop before the supervisor runs. */
  readonly afterEnvelope?: (
    ctx: RunContext,
    port: HostPort,
    report: Record<string, unknown>
  ) => void | Promise<void>;
  /** The configuration file of the supervisor: its name in the state directory and its JSON. */
  readonly configure: (ctx: RunContext) => { readonly name: string; readonly json: unknown };
  /** Files of the run that must not exist before the supervisor runs. */
  readonly fresh: (ctx: RunContext) => readonly string[];
  /** The supervisor command, after `systemd-run --`. */
  readonly command: (ctx: RunContext, configPath: string) => string[];
  readonly timeoutMs: number;
  /** Discard the supervisor output. */
  readonly quiet: boolean;
  /** Check the outputs. Returns whether they pass. */
  readonly collect: (
    ctx: RunContext,
    status: number | null,
    port: HostPort,
    report: Record<string, unknown>
  ) => boolean;
  /**
   * Entries that may stay in the work directory after the run, besides `report.json`. With a
   * list, any other entry fails the run and is removed. Null keeps the task 1.3 probe behavior:
   * no listing.
   */
  readonly keep: readonly string[] | null;
  /**
   * Suffixes of sibling namespaces that the supervisor may name, such as `u` for `<ns>u`. The
   * reap verifies each one too and removes only its exact names. It never starts their envelope.
   */
  readonly siblings?: readonly string[];
  /**
   * Before any host change besides its own work directory, check that the namespace and each
   * sibling hold no cgroup, unit, transient file or labelled container. A namespace that is in
   * use ends the run with exit code 4, and the run touches none of its resources.
   */
  readonly verifyFresh?: boolean;
}

/** The executor configuration of a run, before its bundles and image exist. */
export function hostInput(
  ns: string,
  uid: number,
  work: string,
  containerTool: string,
  seccomp: { readonly path: string; readonly sha256: string }
) {
  return {
    namespace: ns,
    containerTool,
    serviceTool: '/usr/bin/systemctl',
    busTool: '/usr/bin/busctl',
    containerSocket: `/run/user/${uid}/docker.sock`,
    userRuntimeDir: `/run/user/${uid}`,
    cgroupRoot: `/sys/fs/cgroup/user.slice/user-${uid}.slice/user@${uid}.service`,
    stateDir: join(work, 'state'),
    imageId: '',
    seccompProfile: { path: seccomp.path, sha256: seccomp.sha256 },
    gateBundle: { path: '', sha256: '' },
    payloadBundle: { path: '', sha256: '' },
  };
}

/** Run a configured tool with its fixed environment and the run's own client directory. */
export function hostRunTool(
  port: HostPort,
  input: ReturnType<typeof hostInput>,
  clientDir: string
): RunTool {
  return (tool, args, timeout = 120_000) => {
    const env = { ...toolEnvironment(tool, { ...input, profile: undefined } as never) };
    if (tool === 'container') env.DOCKER_CONFIG = clientDir;
    return port.tool(toolPath(tool, input as never), args, env, timeout);
  };
}

/** The work subdirectories that every run removes. */
export const SCRATCH = ['state', 'bundles', 'image', 'client'] as const;

/**
 * Run one guarded plan. Exit codes: 0 pass, 1 failure or unclean reap, 3 deferred by a guard,
 * 4 no fresh namespace. The report goes to `<work>/report.json` and to the output.
 */
export async function runHost(plan: HostRunPlan, port: HostPort): Promise<number> {
  const g = plan.guards(port);
  if (!Object.values(g).every(Boolean)) {
    port.print(JSON.stringify({ deferred: true, guards: g }));
    return 3;
  }
  const uid = port.uid();
  const ns = `${plan.prefix}${port.randomSuffix()}`;
  if (!plan.namespace.test(ns)) return 4;
  // Resolve the tools before the run changes anything.
  let containerTool: string;
  let node: string;
  try {
    containerTool = port.which('docker');
    node = port.which('node');
  } catch {
    port.print(JSON.stringify({ deferred: true, guards: { ...g, tools: false } }));
    return 3;
  }
  const work = join(port.root, 'local/triage/server-isolation', ns);
  if (port.exists(work)) return 4;
  port.mkdir(join(work, 'state'), true);
  const report: Record<string, unknown> = { namespace: 'fresh', ...plan.label, guards: g };
  const tag = `${ns}-worker:probe`;
  const input = hostInput(ns, uid, work, containerTool, plan.seccomp);
  // The harness client gets its own empty client configuration directory.
  port.mkdir(join(work, 'client'), false);
  const run = hostRunTool(port, input, join(work, 'client'));
  // The final reap removes the image tag of the run, so the run must first prove that the exact
  // tag is absent. A tag that exists, or a listing that fails, belongs to someone else: the run
  // stops here and its reap never runs.
  const fresh = listedAbsent(run('container', ownedImageListing(tag)));
  const taken =
    plan.verifyFresh === true
      ? [ns, ...(plan.siblings ?? []).map((s) => `${ns}${s}`)].filter(
          (name) => !namespaceFree(name, uid, run, port)
        )
      : [];
  if (!fresh || taken.length > 0) {
    port.remove(work);
    port.print(JSON.stringify({ namespace: 'in-use', ...plan.label }));
    return 4;
  }
  let code = 1;
  try {
    const before = cleanRevision(port);
    const built = await port.buildBundles(join(work, 'bundles'));
    for (const name of ['gate', 'payload', plan.supervisorBundle])
      if (!built[name] || !port.exists(built[name].file)) throw new Error('bundle missing');
    input.gateBundle = { path: built.gate.file, sha256: built.gate.sha256 };
    input.payloadBundle = { path: built.payload.file, sha256: built.payload.sha256 };
    port.stageImage(node, join(work, 'image'));
    const b = run(
      'container',
      [
        'build',
        '--quiet',
        '--pull=false',
        '--build-arg',
        'SOURCE_DATE_EPOCH=' + IMAGE_EPOCH,
        '--file',
        join(work, 'image', 'Containerfile'),
        '--tag',
        tag,
        join(work, 'image'),
      ],
      300_000
    );
    const imageId = /sha256:[0-9a-f]{64}/.exec(String(b.stdout ?? ''))?.[0];
    if (b.status !== 0 || !imageId) throw new Error('image build failed');
    input.imageId = imageId;
    const config = validateExecutorConfig(input);
    if (!config.ok) throw new Error(`config ${config.reason}`);
    // The supervisor works in the namespace of this run only.
    if (config.value.namespace !== ns) throw new Error('namespace mismatch');
    const after = cleanRevision(port);
    const commit = before.ok && after.ok && before.commit === after.commit ? after.commit : null;
    const ctx: RunContext = { ns, uid, work, node, input, built, run, commit };
    // The run envelope: design section 6, exact limits.
    for (const [unit, limits] of [
      [`${ns}.slice`, DESIGN_ENVELOPE.parent],
      [`${ns}-work.slice`, DESIGN_ENVELOPE.work],
    ] as const) {
      const c = hostCommand({ kind: 'start-slice', unit, limits });
      if (run('bus', [...c.args]).status !== 0) throw new Error('envelope');
    }
    await plan.afterEnvelope?.(ctx, port, report);
    const configured = plan.configure(ctx);
    const configPath = join(work, 'state', configured.name);
    port.writeFile(configPath, JSON.stringify(configured.json));
    if (plan.fresh(ctx).some((f) => port.exists(f))) throw new Error('stale run files');
    const sup = port.supervisor(
      [
        '--user',
        '--scope',
        '--quiet',
        '--collect',
        '--unit',
        `${ns}-sup.scope`,
        '--slice',
        `${ns}.slice`,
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
        ...plan.command(ctx, configPath),
      ],
      {
        PATH: process.env.PATH ?? '/usr/bin:/bin',
        XDG_RUNTIME_DIR: input.userRuntimeDir,
        DBUS_SESSION_BUS_ADDRESS: `unix:path=${input.userRuntimeDir}/bus`,
      },
      plan.timeoutMs,
      plan.quiet
    );
    report.supervisorExit = sup.status;
    code = plan.collect(ctx, sup.status, port, report) ? 0 : 1;
  } catch (e) {
    report.error = String((e as Error).message).slice(0, 200);
  } finally {
    const main = reap(ns, tag, uid, run, port);
    if (plan.siblings && plan.siblings.length > 0) {
      const siblings: Record<string, Record<string, unknown>> = {};
      for (const suffix of plan.siblings)
        siblings[suffix] = reap(`${ns}${suffix}`, null, uid, run, port);
      const all = Object.values(siblings).every((r) => r.clean === true);
      report.reap = { ...main, siblings, clean: main.clean === true && all };
    } else report.reap = main;
    for (const dir of SCRATCH) port.remove(join(work, dir));
    // Nothing but the named outputs may stay. Anything else fails the run and is removed.
    const keep = plan.keep;
    if (keep !== null) {
      let unexpected = 0;
      try {
        for (const entry of port.listDir(work)) {
          if (keep.includes(entry) || entry === 'report.json') continue;
          unexpected++;
          port.remove(join(work, entry));
        }
      } catch {
        unexpected++;
      }
      report.unexpectedOutputs = unexpected;
      if (unexpected > 0) code = 1;
    }
    const text = `${JSON.stringify(report, null, 1)}\n`;
    port.writeFile(join(work, 'report.json'), text);
    port.print(JSON.stringify(report, null, 1));
  }
  const clean = (report.reap as { clean: boolean }).clean;
  return clean ? code : 1;
}

/**
 * True when the namespace holds nothing on this host: no cgroup directory, no unit, no transient
 * unit file and no container with its label. A listing that fails counts as in use.
 */
export function namespaceFree(ns: string, uid: number, run: RunTool, port: HostPort): boolean {
  try {
    const service = `/sys/fs/cgroup/user.slice/user-${uid}.slice/user@${uid}.service`;
    if (port.exists(`${service}/${ns}.slice`)) return false;
    const units = run('service', [
      '--user',
      '--no-pager',
      'list-units',
      '--all',
      '--plain',
      '--no-legend',
      `${ns}.slice`,
      `${ns}-*`,
    ]);
    if (units.status !== 0 || units.stdout.trim() !== '') return false;
    const containers = run('container', [
      'container',
      'ls',
      '--all',
      '--quiet',
      '--filter',
      `label=${NAMESPACE_LABEL}=${ns}`,
    ]);
    if (containers.status !== 0 || containers.stdout.trim() !== '') return false;
    const transient = `/run/user/${uid}/systemd/transient`;
    if (
      port.exists(transient) &&
      port.listDir(transient).some((f) => f === `${ns}.slice` || f.startsWith(`${ns}-`))
    )
      return false;
    return true;
  } catch {
    return false;
  }
}

/**
 * A final listing proves absence only when the tool succeeded and printed nothing. A failed, timed
 * out or killed listing proves nothing, so the reap reports the thing as left and is not clean.
 */
export function listedAbsent(result: ToolResult): boolean {
  return result.status === 0 && String(result.stdout ?? '').trim() === '';
}

/** The final image listing: only images whose reference is exactly the owned tag. */
export function ownedImageListing(tag: string): string[] {
  return ['image', 'ls', '--quiet', '--no-trunc', '--filter', `reference=${tag}`];
}

/**
 * Remove only what this namespace created, then verify. `tag` is the image of the run; a sibling
 * namespace has none. Each final listing must succeed: an unproven absence is reported as left.
 */
export function reap(
  ns: string,
  tag: string | null,
  uid: number,
  run: RunTool,
  port: HostPort
): Record<string, unknown> {
  const parent = `/sys/fs/cgroup/user.slice/user-${uid}.slice/user@${uid}.service/${ns}.slice`;
  if (port.exists(parent)) {
    try {
      port.writeFile(`${parent}/cgroup.kill`, '1');
    } catch {
      // The group may be gone already.
    }
  }
  const ids = String(
    run('container', [
      'container',
      'ls',
      '--all',
      '--quiet',
      '--no-trunc',
      '--filter',
      `label=${NAMESPACE_LABEL}=${ns}`,
    ]).stdout ?? ''
  )
    .split('\n')
    .filter((l) => /^[0-9a-f]{64}$/.test(l));
  let removed = 0;
  for (const id of ids) {
    const name = String(
      run('container', ['container', 'inspect', '--format', '{{.Name}}', id]).stdout ?? ''
    ).trim();
    if (
      workerOrdinal(ns, 'container', name) !== null &&
      run('container', ['container', 'rm', '--force', id]).status === 0
    )
      removed++;
  }
  run('service', ['--user', '--no-pager', 'stop', `${ns}.slice`]);
  if (tag !== null) run('container', ['image', 'rm', tag]);
  const unitsLeft = !listedAbsent(
    run('service', [
      '--user',
      '--no-pager',
      'list-units',
      '--all',
      '--plain',
      '--no-legend',
      `${ns}.slice`,
      `${ns}-*`,
    ])
  );
  const containersLeft = !listedAbsent(
    run('container', [
      'container',
      'ls',
      '--all',
      '--quiet',
      '--filter',
      `label=${NAMESPACE_LABEL}=${ns}`,
    ])
  );
  // Not `image inspect`: its nonzero status also means a timeout or a client failure.
  const image = tag !== null && !listedAbsent(run('container', ownedImageListing(tag)));
  let transient: string[] | null;
  try {
    transient = port.exists(`/run/user/${uid}/systemd/transient`)
      ? port
          .listDir(`/run/user/${uid}/systemd/transient`)
          .filter((f) => f === `${ns}.slice` || f.startsWith(`${ns}-`))
      : [];
  } catch {
    transient = null;
  }
  const clean =
    !port.exists(parent) &&
    !unitsLeft &&
    !containersLeft &&
    !image &&
    transient !== null &&
    transient.length === 0;
  return {
    removedContainers: removed,
    cgroupGone: !port.exists(parent),
    unitsLeft,
    containersLeft,
    imageLeft: image,
    transientLeft: transient === null ? -1 : transient.length,
    clean,
  };
}
