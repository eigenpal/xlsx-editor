/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Names of host resources for one run namespace (server-workbook-calculation, design section 6).
 *
 * A name is built only from the trusted namespace and from run-local ordinals that the executor
 * allocates. A tenant, workbook, session, request or job identifier never enters a unit name, a
 * container name, a label or a path. The namespace has no dash, so `<ns>-*` cannot match the
 * units of another namespace that only starts with the same letters.
 */

/** Lower-case letter, then 2 to 15 lower-case letters or digits. No dash and no dot. */
export const NAMESPACE_PATTERN = /^[a-z][a-z0-9]{2,15}$/;

/** A container ID as the container runtime prints it: 64 lower-case hexadecimal digits. */
export const CONTAINER_ID_PATTERN = /^[0-9a-f]{64}$/;

/** The label key that marks a container of this executor. Its value is the namespace. */
export const NAMESPACE_LABEL = 'dev.xlsx-editor.isolation.namespace';
/** The label key that holds the worker ordinal of a container. */
export const WORKER_LABEL = 'dev.xlsx-editor.isolation.worker';

export const isPositiveOrdinal = (value: unknown): value is number =>
  typeof value === 'number' && Number.isSafeInteger(value) && value > 0;

/** Match only names that runNames can issue. An inspected container has a leading slash. */
export function workerOrdinal(
  namespace: string,
  kind: 'container' | 'slice',
  name: string
): number | null {
  if (!NAMESPACE_PATTERN.test(namespace)) return null;
  const prefix = kind === 'container' ? `/${namespace}-w` : `${namespace}-work-w`;
  if (!name.startsWith(prefix)) return null;
  const suffix = name.slice(prefix.length);
  const match =
    kind === 'container'
      ? /^([1-9]\d{0,15})$/.exec(suffix)
      : /^([1-9]\d{0,15})\.slice$/.exec(suffix);
  if (!match) return null;
  const ordinal = Number(match[1]);
  return isPositiveOrdinal(ordinal) ? ordinal : null;
}

export interface RunNames {
  readonly namespace: string;
  /** Top-level slice of the user manager that holds the whole run. */
  readonly parentSlice: string;
  /** Slice that holds every worker slice. */
  readonly workSlice: string;
  /** Scope of the supervisor, a sibling of the work slice. */
  readonly supervisorScope: string;
  readonly workerSlice: (worker: number) => string;
  readonly container: (worker: number) => string;
  /** The exact unit patterns of this namespace for a unit listing. */
  readonly unitPatterns: readonly string[];
}

export function runNames(namespace: string): RunNames | null {
  if (typeof namespace !== 'string' || !NAMESPACE_PATTERN.test(namespace)) return null;
  const ordinal = (worker: number): number => {
    if (!isPositiveOrdinal(worker)) throw new RangeError('worker ordinal');
    return worker;
  };
  return Object.freeze({
    namespace,
    parentSlice: `${namespace}.slice`,
    workSlice: `${namespace}-work.slice`,
    supervisorScope: `${namespace}-sup.scope`,
    workerSlice: (worker: number) => `${namespace}-work-w${ordinal(worker)}.slice`,
    container: (worker: number) => `${namespace}-w${ordinal(worker)}`,
    unitPatterns: Object.freeze([`${namespace}.slice`, `${namespace}-*`]),
  });
}

/**
 * The cgroup directory of a slice, relative to the user manager group. The service manager nests
 * `a-b-c.slice` as `a.slice/a-b.slice/a-b-c.slice`.
 */
export function sliceRelativePath(slice: string): string {
  const stem = slice.slice(0, -'.slice'.length);
  const parts = stem.split('-');
  const out: string[] = [];
  for (let i = 0; i < parts.length; i++) out.push(`${parts.slice(0, i + 1).join('-')}.slice`);
  return out.join('/');
}

/** The scope that the container runtime creates for a container inside its parent slice. */
export function containerScopeName(containerId: string): string {
  if (!CONTAINER_ID_PATTERN.test(containerId)) throw new RangeError('container id');
  return `docker-${containerId}.scope`;
}

/** Allocates run-local ordinals. They are opaque counters, never derived from outside input. */
export class OrdinalAllocator {
  #next = 1;
  next(): number {
    const value = this.#next;
    if (!Number.isSafeInteger(value + 1)) throw new RangeError('ordinal space exhausted');
    this.#next = value + 1;
    return value;
  }
}
