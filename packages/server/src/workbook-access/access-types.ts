/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The host shapes of the workbook access facade (`access.ts`): its options and its methods, for
 * read-only, editable and supervised editable sessions. Declarations only.
 */

import type { HostAuthority } from '../authority/authority.ts';
import type { SaveAccessResult } from './copy-types.ts';
import type {
  WorkbookAccessCounters,
  WorkbookAccessLimits,
  WorkbookEditLimits,
  WorkbookSaveLimits,
} from './limits.ts';
import type {
  AccessResult,
  CalculationAccessResult,
  DeliveredPage,
  DeliveredWrite,
  OpenReadInput,
  OpenedSession,
  ReadSessionHandle,
  WorkbookEditBackend,
  WorkbookReadBackend,
  WorkbookSaveBackend,
} from './types.ts';

export interface WorkbookReadAccessOptions<Summary, Request, Page> {
  /** The real host authority. The facade uses only its gate. */
  readonly host: HostAuthority;
  /** Owned by this facade for its lifetime. A second facade on the same backend is refused. */
  readonly backend: WorkbookReadBackend<Summary, Request, Page>;
  /** Random text for session generations. Defaults to the platform's cryptographic UUID. */
  readonly random?: () => string;
  /** Each limit can only be lowered from its design value. */
  readonly limits?: Partial<WorkbookAccessLimits>;
}

export interface WorkbookReadAccess<Summary, Page> {
  open(input: OpenReadInput): Promise<AccessResult<OpenedSession<Summary>>>;
  /** Reads under `token`, which must be a grant of the session owner for the same document. */
  read(
    handle: ReadSessionHandle,
    token: string,
    request: unknown
  ): Promise<AccessResult<DeliveredPage<Page>>>;
  close(handle: ReadSessionHandle): Promise<AccessResult<void>>;
  /**
   * Closes every session. Every later call is refused, except a close or dispose that retries a
   * refused close handoff. The backend stays owned.
   */
  dispose(): Promise<DisposeReport>;
  counters(): WorkbookAccessCounters;
}

export interface WorkbookEditAccessOptions<Summary, Request, Page, Answer> extends Omit<
  WorkbookReadAccessOptions<Summary, Request, Page>,
  'backend'
> {
  readonly backend: WorkbookEditBackend<Summary, Request, Page, Answer>;
  /** Each limit can only be lowered from its design value. */
  readonly editLimits?: Partial<WorkbookEditLimits>;
}

export interface WorkbookEditAccess<Summary, Page, Answer> extends WorkbookReadAccess<
  Summary,
  Page
> {
  /**
   * Runs one raw command (`Uint8Array`) under `token`, which must be a grant of the session owner
   * with `workbook.edit` and `workbook.read` on the document. See `writes.ts`.
   */
  write(
    handle: ReadSessionHandle,
    token: string,
    input: unknown
  ): Promise<AccessResult<DeliveredWrite<Answer, Summary>>>;
}

/** What a dispose left behind. */
export interface DisposeReport {
  /** Sessions whose close handoff the backend refused. They keep their locks until a retry. */
  readonly retained: number;
}

export interface WorkbookSaveAccessOptions<Summary, Request, Page, Answer> extends Omit<
  WorkbookEditAccessOptions<Summary, Request, Page, Answer>,
  'backend'
> {
  readonly backend: WorkbookSaveBackend<Summary, Request, Page, Answer>;
  /** Each limit can only be lowered from its design value. */
  readonly saveLimits?: Partial<WorkbookSaveLimits>;
}

export interface WorkbookSaveAccess<Summary, Page, Answer> extends WorkbookEditAccess<
  Summary,
  Page,
  Answer
> {
  /**
   * Saves a copy of the session at `input.revision` under `token`, which must be a grant of the
   * session owner with `workbook.read` and `output.deliver` on the document, and also
   * `workbook.calculate` for `calculate-and-save`. See `saves.ts` and `copy-types.ts`.
   */
  save(handle: ReadSessionHandle, token: string, input: unknown): Promise<SaveAccessResult>;
  /**
   * Runs one explicit calculation of the revision that the session delivered last, under `token`,
   * which must be a grant of the session owner with `workbook.calculate` and `workbook.read` on
   * the document. `input` is `{ revision, job: 'explicit', mode, scope, signal? }`, as a
   * calculation request. The answer holds revisions, the private writer token, codes and aggregate counts. See
   * `calculations.ts`.
   */
  calculate(
    handle: ReadSessionHandle,
    token: string,
    input: unknown
  ): Promise<CalculationAccessResult>;
}
