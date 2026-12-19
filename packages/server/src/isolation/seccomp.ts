/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Compatibility check of an operator-supplied system call profile (server-workbook-calculation,
 * design section 6: "Deny outbound connections, child creation and access to host secrets").
 *
 * The project ships no profile. The operator pins one by path and SHA-256. This module checks
 * the parsed profile for the properties that the worker contract needs. It does not prove that
 * the profile is safe in other respects: the live negative controls in
 * `scripts/server-isolation/` do that for a host.
 *
 * Rules that apply only with a capability are ignored, because the worker drops every
 * capability. Rules for other architectures are ignored.
 */

/** Largest profile that the executor reads. */
export const MAX_PROFILE_BYTES = 256 * 1024;

export type SeccompProblem =
  | 'profile-shape'
  | 'default-allows'
  | 'notify-action'
  | 'process-creation-allowed'
  | 'clone-unconditional'
  | 'clone-namespaces'
  | 'clone3-allowed';

const DENY_DEFAULTS = new Set([
  'SCMP_ACT_ERRNO',
  'SCMP_ACT_KILL',
  'SCMP_ACT_KILL_THREAD',
  'SCMP_ACT_KILL_PROCESS',
  'SCMP_ACT_TRAP',
]);
const PERMISSIVE = new Set(['SCMP_ACT_ALLOW', 'SCMP_ACT_LOG', 'SCMP_ACT_TRACE']);

/** `clone` flags (Linux UAPI `sched.h`). */
const CLONE_THREAD = 0x0001_0000;
const CLONE_NAMESPACES =
  0x0002_0000 | // new mount namespace
  0x0200_0000 | // new cgroup namespace
  0x0400_0000 | // new UTS namespace
  0x0800_0000 | // new IPC namespace
  0x1000_0000 | // new user namespace
  0x2000_0000 | // new PID namespace
  0x4000_0000; // new network namespace

/** The architecture names that the profile format uses for this host. */
export function hostArchitectures(arch: string): readonly string[] {
  if (arch === 'x64') return ['amd64', 'x86_64', 'SCMP_ARCH_X86_64'];
  if (arch === 'arm64') return ['arm64', 'aarch64', 'SCMP_ARCH_AARCH64'];
  return [];
}

interface Rule {
  readonly action: string;
  readonly names: readonly string[];
  readonly args: readonly { index: number; op: string; value: number; valueTwo: number }[];
  readonly includesCaps: boolean;
  readonly includesArches: readonly string[];
  readonly excludesArches: readonly string[];
}

const strings = (v: unknown): readonly string[] | null =>
  v === undefined ? [] : Array.isArray(v) && v.every((s) => typeof s === 'string') ? v : null;

function readRule(raw: unknown): Rule | null {
  if (raw === null || typeof raw !== 'object' || Array.isArray(raw)) return null;
  const r = raw as Record<string, unknown>;
  const names = strings(r.names);
  if (typeof r.action !== 'string' || names === null) return null;
  const args: Rule['args'][number][] = [];
  if (r.args !== undefined && r.args !== null) {
    if (!Array.isArray(r.args)) return null;
    for (const a of r.args) {
      if (a === null || typeof a !== 'object') return null;
      const x = a as Record<string, unknown>;
      const num = (v: unknown): number | null =>
        v === undefined ? 0 : typeof v === 'number' && Number.isSafeInteger(v) && v >= 0 ? v : null;
      const index = num(x.index);
      const value = num(x.value);
      const valueTwo = num(x.valueTwo);
      if (index === null || value === null || valueTwo === null || typeof x.op !== 'string')
        return null;
      args.push({ index, op: x.op, value, valueTwo });
    }
  }
  const includes = (r.includes ?? {}) as Record<string, unknown>;
  const excludes = (r.excludes ?? {}) as Record<string, unknown>;
  const inCaps = strings(includes.caps);
  const inArches = strings(includes.arches);
  const exArches = strings(excludes.arches);
  if (inCaps === null || inArches === null || exArches === null) return null;
  return {
    action: r.action,
    names,
    args,
    includesCaps: inCaps.length > 0,
    includesArches: inArches,
    excludesArches: exArches,
  };
}

/** `true` when an allowing `clone` rule admits only thread creation without a new namespace. */
function cloneRuleIsThreadOnly(rule: Rule): boolean {
  if (rule.args.length === 0) return false;
  // Each condition must hold. One masked-equality condition on the flags argument must require
  // `CLONE_THREAD` and forbid every namespace flag.
  return rule.args.some(
    (a) =>
      a.index === 0 &&
      a.op === 'SCMP_CMP_MASKED_EQ' &&
      (a.value & CLONE_THREAD) !== 0 &&
      (a.valueTwo & CLONE_THREAD) !== 0 &&
      (a.value & CLONE_NAMESPACES) === CLONE_NAMESPACES &&
      (a.valueTwo & CLONE_NAMESPACES) === 0
  );
}

/**
 * Check a parsed profile. Returns `null` when it is compatible, or the first problem found.
 */
export function checkSeccompProfile(
  profile: unknown,
  arch: string = process.arch
): SeccompProblem | null {
  if (profile === null || typeof profile !== 'object' || Array.isArray(profile))
    return 'profile-shape';
  const p = profile as Record<string, unknown>;
  if (typeof p.defaultAction !== 'string' || !Array.isArray(p.syscalls)) return 'profile-shape';
  if (!DENY_DEFAULTS.has(p.defaultAction)) return 'default-allows';
  if (p.listenerPath !== undefined) return 'notify-action';
  const host = hostArchitectures(arch);
  if (host.length === 0) return 'profile-shape';
  let cloneAllowed = false;
  for (const raw of p.syscalls) {
    const rule = readRule(raw);
    if (rule === null) return 'profile-shape';
    if (rule.action === 'SCMP_ACT_NOTIFY') return 'notify-action';
    if (rule.includesCaps) continue;
    if (rule.includesArches.length > 0 && !rule.includesArches.some((a) => host.includes(a)))
      continue;
    if (rule.excludesArches.some((a) => host.includes(a))) continue;
    if (!PERMISSIVE.has(rule.action)) continue;
    for (const name of rule.names) {
      if (name === 'fork' || name === 'vfork') return 'process-creation-allowed';
      if (name === 'clone3') return 'clone3-allowed';
      if (name === 'clone') {
        if (rule.args.length === 0) return 'clone-unconditional';
        if (!cloneRuleIsThreadOnly(rule)) return 'clone-namespaces';
        cloneAllowed = true;
      }
    }
  }
  // Threads need `clone` with `CLONE_THREAD`. A profile without it would stop the runtime, which
  // is safe, but it is not compatible with a Node.js worker.
  return cloneAllowed ? null : 'profile-shape';
}
