/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Shared helpers of the workbook supervisor tests: a synthetic workbook, the in-process host
// with one synthetic reader per worker, and drivers that move the manual clock in small steps.
import { expect } from 'bun:test';
import { type WorkbookHandlers, workbookHandlers } from '../../workbook/handlers';
import type { OpenSummary, ViewPage, ViewQuery, WorkbookInput } from '../../workbook/protocol';
import {
  type ReaderFaults,
  type SyntheticBook,
  SyntheticReader,
  encodeBook,
} from '../../workbook/__tests__/test-reader';
import type { OpenRequest, SupervisorCommand } from '../supervisor-types';
import { harness, recordingSink } from './fakes';

export const KEY = { tenant: 1, workbook: 11, session: 101 };
export const BOOK: SyntheticBook = {
  stale: true,
  sheets: [
    [
      { r: 0, c: 0, v: { kind: 'number', value: 3 } },
      { r: 0, c: 1, v: { kind: 'number', value: 5 }, f: true },
      { r: 2, c: 0, v: { kind: 'string', value: 'marker-text' } },
      { r: 7, c: 3, v: { kind: 'unknown' } },
      { r: 900, c: 9, v: { kind: 'boolean', value: false } },
    ],
  ],
};
export const BYTES = encodeBook(BOOK);
export const AREA = { r0: 0, c0: 0, r1: 1_048_575, c1: 16_383 };

export type Host = ReturnType<typeof harness>;

export function workbookHost(
  faults: ReaderFaults = {},
  wrap: (h: WorkbookHandlers) => Partial<WorkbookHandlers> = (h) => h,
  residency: Parameters<typeof harness>[2] = {},
  extra: Parameters<typeof harness>[1] = {}
) {
  const readers: SyntheticReader[] = [];
  const h = harness(
    () => {
      const reader = new SyntheticReader(faults);
      readers.push(reader);
      const handlers = workbookHandlers(reader, { maxInputBytes: 4096, maxPageBytes: 4096 });
      const { open, view } = { ...handlers, ...wrap(handlers) };
      return { open, view };
    },
    { sessionFormat: 'workbook', ...extra },
    residency
  );
  return { h, readers };
}

export function input(bytes: Uint8Array, declared = bytes.length, chunk = 100): WorkbookInput {
  return {
    declaredBytes: declared,
    chunks: (async function* () {
      for (let at = 0; at < bytes.length; at += chunk) yield bytes.slice(at, at + chunk);
    })(),
  };
}

/**
 * Runs a supervisor call while the fake links deliver bytes. The clock moves in small steps, so
 * the outside memory reading after a load arrives, but stays far below the upload deadline.
 */
export async function settle<T>(h: Host, promise: Promise<T>): Promise<T> {
  let done = false;
  void promise.finally(() => {
    done = true;
  });
  for (let i = 0; i < 50 && !done; i++) await h.advance(50);
  return promise;
}

export const open = (h: Host, request: OpenRequest) => settle(h, h.supervisor.open(request));

export const query = (
  maxCells: number,
  after: ViewQuery['after'] = null,
  revision = 1
): ViewQuery => ({
  revision,
  generation: 0,
  sheet: 0,
  area: AREA,
  maxCells,
  after,
});

export async function read(
  h: Host,
  request: number,
  q: ViewQuery,
  extra: Partial<SupervisorCommand> = {}
) {
  const out = recordingSink();
  const pages: ViewPage[] = [];
  const sent = h.supervisor.submit({
    kind: 'view',
    ...KEY,
    request,
    revision: q.revision,
    query: q,
    sink: { ...out.sink, view: (page) => pages.push(page) },
    ...extra,
  });
  await h.advance(100);
  return { sent, out, page: pages[0], pages };
}

export const SUMMARY: OpenSummary = {
  revision: 1,
  generation: 0,
  sheets: 1,
  formulaCells: null,
  workbookStale: true,
  staleSheets: 1,
  calcMode: 'auto',
  evaluations: 0,
};

/** No session phase and no charged byte remain: residency holds nothing for the session. */
export function holdsNothing(h: Host): void {
  const phases = Object.values(h.supervisor.counters().residency.sessions);
  expect(phases.reduce((n, v) => n + v, 0)).toBe(0);
  expect(h.supervisor.counters().residency.storage.chargedBytes).toBe(0);
}

/** A source that never gives a chunk, and records its release. */
export function stalledInput(): { input: WorkbookInput; released: () => number } {
  let released = 0;
  const chunks = {
    [Symbol.asyncIterator]: () => ({
      next: () => new Promise<IteratorResult<Uint8Array>>(() => undefined),
      return: async () => {
        released++;
        return { done: true as const, value: undefined };
      },
    }),
  };
  return { input: { declaredBytes: 10, chunks }, released: () => released };
}
