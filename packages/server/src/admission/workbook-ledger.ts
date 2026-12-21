/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The admission memory of one workbook of one tenant: input budgets, failures, session generations
 * and request identities (design section 6: "A retry consumes the same job budget", "Quarantine
 * repeated failures by input revision", "Never reset a budget"; section 2: "Reject reused IDs with
 * different content. Expired IDs require resynchronization"; section 6, "Lifetime": "Keep an
 * expiry watermark").
 *
 * An input is one queue at one revision. Every run for an input charges one budget until a run
 * completes, whichever request started it. So a new request identity, a retry, a merged request or
 * an evicted request identity can never restart the budget.
 *
 * Every table is bounded. An entry that holds live work is never dropped. When a table is full, an
 * entry that carries nothing goes first. Otherwise the entry with the lowest number goes, and a
 * floor (an expiry watermark) rises to that number. Later work at or below the floor is refused as
 * expired. This needs increasing session generations, request identifiers and revisions. A smaller
 * number after a larger one is refused, never treated as new.
 *
 * Each `check*` method answers without a change, so the caller can check every table before it
 * commits one. The matching mutating method then makes the same choice.
 *
 * A ledger that holds a charged input, or a floor from a dropped charged input, is never dropped,
 * so no time can restore a budget. A ledger without charges goes when it holds no live work and
 * either holds nothing or stayed untouched for the retention time.
 */
import {
  type CancelReason,
  type EndCause,
  type QueueKind,
  type RefusalReason,
  saturatingAdd,
} from './codes';
import type { AdmissionRequest } from './controller-types';
import type { AdmissionLimits } from './limits';
import { TokenBucket } from './token-bucket';

export interface InputEntry {
  readonly queue: QueueKind;
  readonly revision: number;
  /** Charged CPU of the runs since the last completion. */
  cpuMicros: number;
  /**
   * Elapsed time charged since the last completion, up to `chargedThroughMs`. Read the current
   * value with `inputElapsedMs`, which adds the open interval while a job is live.
   */
  elapsedMs: number;
  chargedThroughMs: number;
  /**
   * Queue wait of live jobs that moved on to a newer revision. It counts against the budget, but it
   * is not a charge: a completion retires it, and any other end keeps it (`settleProvisional`).
   */
  provisionalMs: number;
  /** Runs started since the last completion. */
  attempts: number;
  /** Failed runs at this input. At the threshold, the input is in quarantine. */
  failures: number;
  /** Live jobs for this input. */
  live: number;
}

/**
 * The elapsed time charged to an input at `now`. Time counts once while at least one job of the
 * input is live, queued or running. So jobs that overlap share each interval, and a gap with no
 * live job costs nothing. Queue wait counts, also for a job that never starts.
 */
export function inputElapsedMs(input: InputEntry, now: number): number {
  return saturatingAdd(
    saturatingAdd(input.elapsedMs, input.provisionalMs),
    openIntervalMs(input, now)
  );
}

/** The live interval not yet in `elapsedMs`. It never includes `provisionalMs`. */
function openIntervalMs(input: InputEntry, now: number): number {
  return input.live > 0 ? Math.max(0, now - input.chargedThroughMs) : 0;
}

/** Folds the open interval into `elapsedMs` and moves the mark to `now`. */
function chargeThrough(input: InputEntry, now: number): void {
  input.elapsedMs = saturatingAdd(input.elapsedMs, openIntervalMs(input, now));
  input.chargedThroughMs = Math.max(input.chargedThroughMs, now);
}

/** Adds a live job to an input. The first live job opens the interval at `now`. */
export function openInput(input: InputEntry, now: number): void {
  chargeThrough(input, now);
  input.live += 1;
}

/** Removes a live job from an input after the open interval is charged up to `now`. */
export function closeInput(input: InputEntry, now: number): void {
  chargeThrough(input, now);
  input.live -= 1;
}

export interface RequestLink {
  readonly queue: QueueKind;
  readonly revision: number;
  readonly bodyBytes: number;
  readonly scope: number;
  /** The live job, or the last job that served this request. */
  job: number;
  live: boolean;
  cause: EndCause | undefined;
  /** Why the last job that served this request was asked to stop, if it was. */
  cancelReason?: CancelReason | undefined;
}

export interface SessionRecord {
  readonly session: number;
  readonly links: Map<number, RequestLink>;
  /** Requests at or below this identifier were forgotten. */
  floor: number;
  live: number;
  /** Progress updates that reach the client for this session, across all its jobs. */
  readonly progress: TokenBucket;
}

export type LedgerMiss = 'request-expired' | 'ledger-full';

export class WorkbookLedger {
  readonly tenant: number;
  readonly workbook: number;
  readonly #limits: AdmissionLimits;
  readonly #inputs = new Map<string, InputEntry>();
  readonly #inputFloor: Record<QueueKind, number> = { calculation: 0, edit: 0 };
  readonly #sessions = new Map<number, SessionRecord>();
  #sessionFloor = 0;
  live = 0;
  touchedMs: number;
  /** Session ids that `session` dropped, so the caller can drop its session index. */
  readonly evictedSessions: number[] = [];

  constructor(tenant: number, workbook: number, limits: AdmissionLimits, nowMs: number) {
    this.tenant = tenant;
    this.workbook = workbook;
    this.#limits = limits;
    this.touchedMs = nowMs;
  }

  // ---- Inputs -------------------------------------------------------------------------------

  /** Can an entry for this input exist after a commit? No change. */
  checkInput(queue: QueueKind, revision: number): true | LedgerMiss {
    if (this.#inputs.has(inputKey(queue, revision))) return true;
    if (revision <= this.#inputFloor[queue]) return 'request-expired';
    if (this.#inputs.size < this.#limits.inputEntries) return true;
    const victim = this.#inputVictim();
    if (victim === undefined) return 'ledger-full';
    if (charged(victim) && victim.queue === queue && revision <= victim.revision) {
      return 'request-expired';
    }
    return true;
  }

  /** Finds an input entry. `create` makes room after a passing `checkInput`. */
  input(queue: QueueKind, revision: number, create: boolean): InputEntry | LedgerMiss | undefined {
    const found = this.#inputs.get(inputKey(queue, revision));
    if (found !== undefined) return found;
    if (revision <= this.#inputFloor[queue]) return 'request-expired';
    if (!create) return undefined;
    const check = this.checkInput(queue, revision);
    if (check !== true) return check;
    if (this.#inputs.size >= this.#limits.inputEntries) {
      const victim = this.#inputVictim();
      if (victim === undefined) return 'ledger-full';
      this.#inputs.delete(inputKey(victim.queue, victim.revision));
      if (charged(victim)) {
        this.#inputFloor[victim.queue] = Math.max(this.#inputFloor[victim.queue], victim.revision);
      }
    }
    const entry: InputEntry = {
      queue,
      revision,
      cpuMicros: 0,
      elapsedMs: 0,
      chargedThroughMs: 0,
      provisionalMs: 0,
      attempts: 0,
      failures: 0,
      live: 0,
    };
    this.#inputs.set(inputKey(queue, revision), entry);
    return entry;
  }

  /**
   * Settles the provisional queue wait of a job that moved from `entry` to a newer revision. A
   * completion retires it. Any other end keeps it as a charge. If the entry was dropped meanwhile,
   * the charge goes to its replacement, or else to the floor, so the input cannot run again.
   */
  settleProvisional(entry: InputEntry, ms: number, keep: boolean): void {
    entry.provisionalMs = Math.max(0, entry.provisionalMs - ms);
    if (!keep) return;
    const current = this.#inputs.get(inputKey(entry.queue, entry.revision));
    if (current !== undefined) current.elapsedMs = saturatingAdd(current.elapsedMs, ms);
    else this.#inputFloor[entry.queue] = Math.max(this.#inputFloor[entry.queue], entry.revision);
  }

  /**
   * An idle entry without charges first, else the idle charged entry with the lowest revision. A
   * provisional queue wait is not a charge: its job settles it, also after the entry is dropped.
   */
  #inputVictim(): InputEntry | undefined {
    let victim: InputEntry | undefined;
    for (const entry of this.#inputs.values()) {
      if (entry.live > 0) continue;
      if (!charged(entry)) return entry;
      if (victim === undefined || entry.revision < victim.revision) victim = entry;
    }
    return victim;
  }

  // ---- Sessions -----------------------------------------------------------------------------

  /** Can a record for this session exist after a commit? No change. */
  checkSession(session: number): true | LedgerMiss {
    if (this.#sessions.has(session)) return true;
    if (session <= this.#sessionFloor) return 'request-expired';
    if (this.#sessions.size < this.#limits.sessionsPerWorkbook) return true;
    const victim = this.#sessionVictim();
    if (victim === undefined) return 'ledger-full';
    if (remembers(victim) && session <= victim.session) return 'request-expired';
    return true;
  }

  /** Finds a session record. `create` makes room after a passing `checkSession`. */
  session(session: number, create: boolean, nowMs: number): SessionRecord | LedgerMiss | undefined {
    const found = this.#sessions.get(session);
    if (found !== undefined) return found;
    if (session <= this.#sessionFloor) return 'request-expired';
    if (!create) return undefined;
    const check = this.checkSession(session);
    if (check !== true) return check;
    if (this.#sessions.size >= this.#limits.sessionsPerWorkbook) {
      const victim = this.#sessionVictim();
      if (victim === undefined) return 'ledger-full';
      this.#sessions.delete(victim.session);
      this.evictedSessions.push(victim.session);
      if (remembers(victim)) this.#sessionFloor = Math.max(this.#sessionFloor, victim.session);
    }
    const record: SessionRecord = {
      session,
      links: new Map(),
      floor: 0,
      live: 0,
      progress: new TokenBucket(this.#limits.progressBurst, this.#limits.progressRefillMs, nowMs),
    };
    this.#sessions.set(session, record);
    return record;
  }

  #sessionVictim(): SessionRecord | undefined {
    let victim: SessionRecord | undefined;
    for (const record of this.#sessions.values()) {
      if (record.live > 0) continue;
      if (!remembers(record)) return record;
      if (victim === undefined || record.session < victim.session) victim = record;
    }
    return victim;
  }

  // ---- Request links ------------------------------------------------------------------------

  /** Finds the link of a request, or reports that its identifier was forgotten. */
  link(record: SessionRecord, request: number): RequestLink | 'request-expired' | undefined {
    const found = record.links.get(request);
    if (found !== undefined) return found;
    return request <= record.floor ? 'request-expired' : undefined;
  }

  /** Can a link for this request exist after a commit? No change. A new session has room. */
  checkLink(record: SessionRecord | undefined, request: number): true | LedgerMiss {
    if (record === undefined || record.links.has(request)) return true;
    if (request <= record.floor) return 'request-expired';
    if (record.links.size < this.#limits.requestLinks) return true;
    const victim = linkVictim(record);
    if (victim === undefined) return 'ledger-full';
    return request <= victim ? 'request-expired' : true;
  }

  /** Adds or replaces a link after a passing `checkLink`. Drops the lowest ended link when full. */
  addLink(record: SessionRecord, request: number, link: RequestLink): boolean {
    if (this.checkLink(record, request) !== true) return false;
    if (!record.links.has(request) && record.links.size >= this.#limits.requestLinks) {
      const victim = linkVictim(record);
      if (victim === undefined) return false;
      record.links.delete(victim);
      record.floor = Math.max(record.floor, victim);
    }
    record.links.set(request, link);
    return true;
  }

  // ---- Lifetime -----------------------------------------------------------------------------

  /**
   * True when the ledger can go. It never goes while it holds live work, a charged input or a
   * floor from a dropped charged input. Otherwise it goes when it holds nothing, or when it stayed
   * untouched for the retention time.
   */
  evictable(nowMs: number): boolean {
    if (this.live > 0) return false;
    for (const entry of this.#inputs.values()) if (charged(entry)) return false;
    if (this.#inputFloor.calculation > 0 || this.#inputFloor.edit > 0) return false;
    if (nowMs - this.touchedMs >= this.#limits.ledgerRetentionMs) return true;
    if (this.#sessionFloor > 0) return false;
    for (const record of this.#sessions.values()) if (remembers(record)) return false;
    return true;
  }

  get sessionIds(): number[] {
    return [...this.#sessions.keys()];
  }

  get sizes(): { readonly inputs: number; readonly sessions: number; readonly links: number } {
    let links = 0;
    for (const record of this.#sessions.values()) links += record.links.size;
    return { inputs: this.#inputs.size, sessions: this.#sessions.size, links };
  }
}

function inputKey(queue: QueueKind, revision: number): string {
  return `${queue}:${revision}`;
}

function charged(entry: InputEntry): boolean {
  return entry.cpuMicros > 0 || entry.elapsedMs > 0 || entry.attempts > 0 || entry.failures > 0;
}

function remembers(record: SessionRecord): boolean {
  return record.links.size > 0 || record.floor > 0;
}

function linkVictim(record: SessionRecord): number | undefined {
  let victim: number | undefined;
  for (const [id, other] of record.links) {
    if (other.live) continue;
    if (victim === undefined || id < victim) victim = id;
  }
  return victim;
}

export function ledgerKey(tenant: number, workbook: number): string {
  return `${tenant}:${workbook}`;
}

/**
 * The bounded set of workbook ledgers, and the index from a session to its ledger, so a session
 * cannot change tenant or workbook. A tenant holds at most `ledgersPerTenant` ledgers. A ledger
 * goes only when `evictable` allows it. The least recently touched such ledger goes first. When
 * none can go, a new workbook is refused.
 */
export class LedgerTable {
  readonly #limits: AdmissionLimits;
  readonly #ledgers = new Map<string, WorkbookLedger>();
  readonly #owner = new Map<number, string>();

  constructor(limits: AdmissionLimits) {
    this.#limits = limits;
  }

  get(key: string): WorkbookLedger | undefined {
    return this.#ledgers.get(key);
  }

  owner(session: number): string | undefined {
    return this.#owner.get(session);
  }

  /**
   * Whether a session can take work for this tenant and workbook, read only: another owner
   * refuses (`invalid-request`), and so does a session id that the workbook ledger already
   * expired (`request-expired`, permanent for that id). `ledger-full` is transient, so it passes
   * here and `submit` decides it then. No ledger, record or owner is made.
   */
  sessionStatus(
    session: number,
    tenant: number,
    workbook: number
  ): 'accepted' | 'invalid-request' | 'request-expired' {
    const key = ledgerKey(tenant, workbook);
    const owner = this.#owner.get(session);
    if (owner !== undefined && owner !== key) return 'invalid-request';
    const check = this.#ledgers.get(key)?.checkSession(session) ?? true;
    return check === 'request-expired' ? check : 'accepted';
  }

  /** Can the ledger, session, input and link of this request exist after a commit? No change. */
  check(req: AdmissionRequest, now: number): RefusalReason | undefined {
    const ledger = this.#ledgers.get(ledgerKey(req.tenant, req.workbook));
    if (ledger === undefined)
      return this.#victim(req.tenant, now) === null ? 'ledger-full' : undefined;
    const session = ledger.checkSession(req.session);
    if (session !== true) return session;
    const input = ledger.checkInput(req.queue, req.revision);
    if (input !== true) return input;
    const record = ledger.session(req.session, false, now);
    const link = ledger.checkLink(typeof record === 'object' ? record : undefined, req.request);
    return link === true ? undefined : link;
  }

  /** Finds or creates the ledger, session record and input entry after a passing `check`. */
  tables(
    req: AdmissionRequest,
    now: number
  ): { ledger: WorkbookLedger; record: SessionRecord; input: InputEntry } | RefusalReason {
    const failed = this.check(req, now);
    if (failed !== undefined) return failed;
    const ledger = this.#ledger(req.tenant, req.workbook, now);
    if (ledger === undefined) return 'ledger-full';
    const record = ledger.session(req.session, true, now);
    for (const evicted of ledger.evictedSessions.splice(0)) this.#owner.delete(evicted);
    if (record === undefined) return 'ledger-full';
    if (typeof record === 'string') return record;
    this.#owner.set(req.session, ledgerKey(req.tenant, req.workbook));
    const input = ledger.input(req.queue, req.revision, true);
    if (input === undefined) return 'ledger-full';
    if (typeof input === 'string') return input;
    return { ledger, record, input };
  }

  sizes(): { ledgers: number; sessions: number; links: number; inputs: number; owners: number } {
    let sessions = 0;
    let links = 0;
    let inputs = 0;
    for (const ledger of this.#ledgers.values()) {
      const size = ledger.sizes;
      sessions += size.sessions;
      links += size.links;
      inputs += size.inputs;
    }
    return { ledgers: this.#ledgers.size, sessions, links, inputs, owners: this.#owner.size };
  }

  /**
   * The ledger to drop before a new one for `tenant`: `undefined` when no drop is needed, `null`
   * when a drop is needed and none is allowed.
   */
  #victim(tenant: number, now: number): [string, WorkbookLedger] | undefined | null {
    let count = 0;
    for (const ledger of this.#ledgers.values()) if (ledger.tenant === tenant) count += 1;
    const tenantFull = count >= this.#limits.ledgersPerTenant;
    if (!tenantFull && this.#ledgers.size < this.#limits.workbookLedgers) return undefined;
    let victim: [string, WorkbookLedger] | undefined;
    for (const entry of this.#ledgers) {
      if (tenantFull && entry[1].tenant !== tenant) continue;
      if (!entry[1].evictable(now)) continue;
      if (victim === undefined || entry[1].touchedMs < victim[1].touchedMs) victim = entry;
    }
    return victim ?? null;
  }

  #ledger(tenant: number, workbook: number, now: number): WorkbookLedger | undefined {
    const key = ledgerKey(tenant, workbook);
    const found = this.#ledgers.get(key);
    if (found !== undefined) return found;
    const victim = this.#victim(tenant, now);
    if (victim === null) return undefined;
    if (victim !== undefined) {
      for (const session of victim[1].sessionIds) this.#owner.delete(session);
      this.#ledgers.delete(victim[0]);
    }
    const ledger = new WorkbookLedger(tenant, workbook, this.#limits, now);
    this.#ledgers.set(key, ledger);
    return ledger;
  }
}
