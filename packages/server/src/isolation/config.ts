/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Trusted configuration of the Linux executor (server-workbook-calculation, design section 6).
 *
 * The operator supplies every external prerequisite explicitly: tool paths, the container socket,
 * the user manager group, a pinned worker image, a pinned system call profile and a pinned
 * worker bundle. Nothing is discovered from the environment, and nothing has a fallback. A
 * missing or malformed field refuses the whole configuration.
 */
import { type Result, err, ok } from './codes';
import { type IsolationProfile, type ProfileLowering, resolveIsolationProfile } from './limits';
import { NAMESPACE_PATTERN } from './naming';

/**
 * A host path that can be passed to a tool as one argument and inside a comma-separated option
 * value. Letters, digits, `.`, `_`, `+`, `@`, `-` and `/` only: no comma, colon, equals sign, space or
 * control character. Absolute and normalized: no `.` or `..` segment and no repeated slash.
 */
const SAFE_PATH = /^(\/[A-Za-z0-9._+@-][A-Za-z0-9._+@-]{0,127}){1,24}$/;
const SHA256 = /^[0-9a-f]{64}$/;
const IMAGE_ID = /^sha256:[0-9a-f]{64}$/;

export function isSafePath(path: unknown): path is string {
  return (
    typeof path === 'string' &&
    path.length <= 1024 &&
    SAFE_PATH.test(path) &&
    !path.split('/').some((segment) => segment === '.' || segment === '..')
  );
}

export interface PinnedFile {
  /** Absolute path of a file that the operator trusts. */
  readonly path: string;
  /** SHA-256 of its exact bytes, lower-case hexadecimal. */
  readonly sha256: string;
}

export interface LinuxExecutorConfigInput {
  /** Run namespace: every unit, container and label of this executor carries it. */
  readonly namespace: string;
  /** Absolute path of the container runtime client. */
  readonly containerTool: string;
  /** Absolute path of the service manager client (unit listing and stop). */
  readonly serviceTool: string;
  /** Absolute path of the bus client (transient slice creation). */
  readonly busTool: string;
  /** Absolute path of the rootless container runtime socket. */
  readonly containerSocket: string;
  /** Runtime directory of the user manager, which holds its bus socket. */
  readonly userRuntimeDir: string;
  /** Group directory of the user manager, below `/sys/fs/cgroup`. */
  readonly cgroupRoot: string;
  /** Supervisor-owned directory for staged copies. The executor creates only children in it. */
  readonly stateDir: string;
  /** The worker image, pinned by content ID. */
  readonly imageId: string;
  /** The system call profile. Without it the executor refuses to launch. */
  readonly seccompProfile: PinnedFile;
  /** The bundled worker entry. */
  readonly gateBundle: PinnedFile;
  /** The bundled trusted payload that the worker entry loads after release. */
  readonly payloadBundle: PinnedFile;
  /** Trusted lower limits. */
  readonly profile?: ProfileLowering;
}

export interface LinuxExecutorConfig extends Omit<LinuxExecutorConfigInput, 'profile'> {
  readonly profile: IsolationProfile;
}

export type ConfigProblem =
  | 'config-shape'
  | 'config-field-unknown'
  | 'namespace'
  | 'tool-path'
  | 'socket-path'
  | 'runtime-dir'
  | 'cgroup-root'
  | 'state-dir'
  | 'image-id'
  | 'pinned-file'
  | 'profile';

const FIELDS = [
  'namespace',
  'containerTool',
  'serviceTool',
  'busTool',
  'containerSocket',
  'userRuntimeDir',
  'cgroupRoot',
  'stateDir',
  'imageId',
  'seccompProfile',
  'gateBundle',
  'payloadBundle',
  'profile',
] as const;

function pinned(value: unknown): value is PinnedFile {
  if (value === null || typeof value !== 'object' || Array.isArray(value)) return false;
  const keys = Object.keys(value);
  if (keys.length !== 2 || !keys.includes('path') || !keys.includes('sha256')) return false;
  const v = value as Record<string, unknown>;
  return isSafePath(v.path) && typeof v.sha256 === 'string' && SHA256.test(v.sha256);
}

/** Validate trusted configuration. The result is frozen. */
export function validateExecutorConfig(input: unknown): Result<LinuxExecutorConfig, ConfigProblem> {
  if (input === null || typeof input !== 'object' || Array.isArray(input))
    return err('config-shape');
  const c = input as Record<string, unknown>;
  for (const key of Object.keys(c)) {
    if (!(FIELDS as readonly string[]).includes(key)) return err('config-field-unknown');
  }
  if (typeof c.namespace !== 'string' || !NAMESPACE_PATTERN.test(c.namespace))
    return err('namespace');
  for (const tool of [c.containerTool, c.serviceTool, c.busTool])
    if (!isSafePath(tool)) return err('tool-path');
  if (!isSafePath(c.containerSocket)) return err('socket-path');
  if (!isSafePath(c.userRuntimeDir) || !/^\/run\/user\/\d{1,10}$/.test(c.userRuntimeDir))
    return err('runtime-dir');
  if (!isSafePath(c.cgroupRoot) || !c.cgroupRoot.startsWith('/sys/fs/cgroup/'))
    return err('cgroup-root');
  if (
    !isSafePath(c.stateDir) ||
    c.stateDir.startsWith('/sys/') ||
    c.stateDir.startsWith('/proc/')
  ) {
    return err('state-dir');
  }
  if (typeof c.imageId !== 'string' || !IMAGE_ID.test(c.imageId)) return err('image-id');
  for (const file of [c.seccompProfile, c.gateBundle, c.payloadBundle])
    if (!pinned(file)) return err('pinned-file');
  const gate = c.gateBundle as PinnedFile;
  const payload = c.payloadBundle as PinnedFile;
  if (gate.path === payload.path) return err('pinned-file');
  const profile = resolveIsolationProfile((c.profile ?? {}) as ProfileLowering);
  if (!profile.ok) return err('profile');
  const freezePin = (p: PinnedFile): PinnedFile =>
    Object.freeze({ path: p.path, sha256: p.sha256 });
  return ok(
    Object.freeze({
      namespace: c.namespace,
      containerTool: c.containerTool as string,
      serviceTool: c.serviceTool as string,
      busTool: c.busTool as string,
      containerSocket: c.containerSocket,
      userRuntimeDir: c.userRuntimeDir,
      cgroupRoot: c.cgroupRoot,
      stateDir: c.stateDir,
      imageId: c.imageId,
      seccompProfile: freezePin(c.seccompProfile as PinnedFile),
      gateBundle: freezePin(gate),
      payloadBundle: freezePin(payload),
      profile: profile.value,
    })
  );
}
