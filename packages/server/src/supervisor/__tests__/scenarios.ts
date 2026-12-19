/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Scenario helpers for the lifecycle and scheduling tests: three sessions and short request
// builders over the in-process harness. Payloads are generated.
import { expect } from 'bun:test';
import { bytes, harness, recordingSink } from './fakes';

export type Host = ReturnType<typeof harness>;
export const A = { tenant: 1, workbook: 11, session: 101 };
export const B = { tenant: 2, workbook: 22, session: 202 };
export const C = { tenant: 3, workbook: 33, session: 303 };
export const handoff = async () => ({ kind: 'handed-off' }) as const;

export async function activate(h: Host, key = A) {
  const opened = h.supervisor.open(key);
  await h.exec.flush();
  const result = await opened;
  await h.exec.flush();
  expect(result.ok).toBe(true);
  return result;
}

export function edit(h: Host, request: number, revision = request, key = A, out = recordingSink()) {
  const data = bytes(4, request);
  const sent = h.supervisor.submit({
    kind: 'echo',
    ...key,
    request,
    revision,
    body: data,
    sink: out.sink,
  });
  return { out, sent, data };
}

export function calc(h: Host, request: number, revision = request, key = A, out = recordingSink()) {
  const sent = h.supervisor.submit({ kind: 'compute', ...key, request, revision, sink: out.sink });
  return { out, sent };
}

export function hold<T>() {
  let resolve!: (value: T) => void;
  const p = new Promise<T>((r) => {
    resolve = r;
  });
  return { p, resolve };
}

export function wait({ signal }: { signal: AbortSignal }) {
  return new Promise<void>((resolve) => {
    if (signal.aborted) resolve();
    else signal.addEventListener('abort', () => resolve(), { once: true });
  });
}
