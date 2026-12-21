/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Run-local numeric ordinals for the backend key. One set of tables per facade, never a module
 * global.
 *
 * Session ordinals are fresh on every open and never given out again, so a late reply or a cursor
 * of an old session cannot match a new one.
 *
 * Owner ordinals are stable. A tenant keeps one ordinal, and a document keeps one ordinal inside
 * its tenant, for as long as the backend can remember them: its admission keeps budgets, charges,
 * failures and request floors under these numbers. A reopen of the same document must reach the
 * same memory, or a closed session would leave its memory behind and a reopen would start with a
 * fresh budget. So an owner without a session stays in the table until the backend confirms that
 * it holds no memory of it. Only then can the facade drop it, and a later open gets a new ordinal.
 *
 * Every table is bounded. When a table is full, the facade asks the backend about the owners
 * without a session, the longest idle first, at most `RECLAIM_CHECKS` times for one open. An owner
 * that the backend still remembers moves to the end of the order, so the next open asks about
 * other owners first: owners that a backend keeps for good cannot hide owners that it forgot. If
 * no owner can go, the open is refused. Nothing is ever dropped without the confirmation.
 *
 * The backend answer is a host callback. While it runs, the table refuses a nested `acquire`, so no
 * owner can gain a session, and no owner can go, during a check. A release inside it only adds an
 * idle owner, after the copy of the order that the scan reads.
 */

/** The ordinals of an owner, as the backend sees them. */
export interface OwnerOrdinals {
  readonly tenant: number;
  readonly workbook: number;
}

/** An owner that the backend may remember: a tenant, or a document of a tenant. */
export interface OwnerKey {
  readonly tenant: number;
  /** Absent for the tenant itself. */
  readonly workbook?: number;
}

export interface OwnerLimits {
  readonly tenants: number;
  readonly documents: number;
  readonly documentsPerTenant: number;
}

/** Backend checks for one open that finds a table full. A fixed bound on the cost of an open. */
export const RECLAIM_CHECKS = 64;

/** Fresh numbers that are never given out again. */
export class Ordinals {
  private last = 0;

  next(): number {
    if (this.last >= Number.MAX_SAFE_INTEGER) throw new RangeError('Ordinal limit reached.');
    this.last += 1;
    return this.last;
  }
}

interface DocumentEntry {
  readonly tenant: TenantEntry;
  readonly identity: string;
  readonly ordinal: number;
  /** Sessions of this document, in any phase before `closed`. */
  holders: number;
}

interface TenantEntry {
  readonly identity: string;
  readonly ordinal: number;
  readonly documents: Map<string, DocumentEntry>;
  /** Documents of this tenant without a session, the longest idle first. */
  readonly idle: Set<DocumentEntry>;
}

/** `null`: the check budget of this open is spent, so the scan stops. */
type Forgot = (owner: OwnerKey) => boolean | null;

export class OwnerTable {
  /** Tenants, in the order of the reclaim scan: rotated after each refused check. */
  private readonly tenants = new Map<string, TenantEntry>();
  /** Documents without a session over all tenants, the longest idle first. */
  private readonly idle = new Set<DocumentEntry>();
  private documentCount = 0;
  /** A backend answer is running: a nested `acquire` is refused. */
  private checking = false;
  /** Owners dropped after the backend confirmed that it forgot them. */
  forgotten = 0;
  /** Backend checks, over the life of the table. */
  checks = 0;

  constructor(
    private readonly limits: OwnerLimits,
    private readonly ordinals: Ordinals,
    /** `true` only when the backend holds no memory of the owner. Contained by the caller. */
    private readonly backendForgot: (owner: OwnerKey) => boolean
  ) {}

  /**
   * The stable ordinals of the document of a tenant, with one more holder. `null` when a table
   * is full and no owner without a session can go, or when called from inside a backend answer.
   */
  acquire(tenant: string, document: string): OwnerOrdinals | null {
    if (this.checking) return null;
    let tenantEntry = this.tenants.get(tenant);
    let entry = tenantEntry?.documents.get(document);
    if (entry === undefined) {
      // The reclaim never drops the tenant of this open: it runs the tenant reclaim only when
      // this tenant has no entry.
      if (!this.makeRoom(tenant)) return null;
      if (tenantEntry === undefined) {
        tenantEntry = {
          identity: tenant,
          ordinal: this.ordinals.next(),
          documents: new Map(),
          idle: new Set(),
        };
        this.tenants.set(tenant, tenantEntry);
      }
      entry = {
        tenant: tenantEntry,
        identity: document,
        ordinal: this.ordinals.next(),
        holders: 0,
      };
      tenantEntry.documents.set(document, entry);
      this.documentCount += 1;
    }
    entry.holders += 1;
    this.idle.delete(entry);
    entry.tenant.idle.delete(entry);
    return Object.freeze({ tenant: entry.tenant.ordinal, workbook: entry.ordinal });
  }

  /** One holder less. The owner stays, with its ordinals, until the backend forgets it. */
  release(tenant: string, document: string): void {
    const entry = this.tenants.get(tenant)?.documents.get(document);
    if (entry === undefined || entry.holders <= 0) return;
    entry.holders -= 1;
    if (entry.holders > 0) return;
    this.idle.add(entry);
    entry.tenant.idle.add(entry);
  }

  get tenantCount(): number {
    return this.tenants.size;
  }

  get documentTotal(): number {
    return this.documentCount;
  }

  /** Documents without a session. */
  get idleTotal(): number {
    return this.idle.size;
  }

  /** Which holders can prevent a new document from entering a full owner table. No backend calls. */
  cleanupScope(tenant: string, document: string): 'tenant' | 'any' | null {
    const own = this.tenants.get(tenant);
    if (own?.documents.has(document)) return null;
    if (own && own.documents.size >= this.limits.documentsPerTenant) return 'tenant';
    if (!own && this.tenants.size >= this.limits.tenants) return 'any';
    return this.documentCount >= this.limits.documents ? 'any' : null;
  }

  /** Makes room for a new document of `tenant`, with at most `RECLAIM_CHECKS` backend checks. */
  private makeRoom(tenant: string): boolean {
    let budget = RECLAIM_CHECKS;
    const forgot: Forgot = (owner) => {
      if (budget <= 0) return null;
      budget -= 1;
      this.checks += 1;
      this.checking = true;
      try {
        return this.backendForgot(owner);
      } finally {
        this.checking = false;
      }
    };
    const own = this.tenants.get(tenant);
    if (own === undefined && this.tenants.size >= this.limits.tenants) {
      if (!this.reclaimTenant(forgot)) return false;
    }
    if (own !== undefined && own.documents.size >= this.limits.documentsPerTenant) {
      if (!this.reclaimDocument(own.idle, forgot)) return false;
    }
    if (this.documentCount >= this.limits.documents) {
      if (!this.reclaimDocument(this.idle, forgot)) return false;
    }
    return true;
  }

  /**
   * Drops the first document in `order` that the backend forgot. Each document that it still
   * remembers moves to the end of both idle orders. The scan reads a copy of the order.
   */
  private reclaimDocument(order: Set<DocumentEntry>, forgot: Forgot): boolean {
    for (const entry of [...order]) {
      const answer = forgot({ tenant: entry.tenant.ordinal, workbook: entry.ordinal });
      if (answer === null) return false;
      if (answer) {
        this.dropDocument(entry);
        return true;
      }
      this.rotateDocument(entry);
    }
    return false;
  }

  /**
   * Drops the first tenant without a session whose documents and then the tenant itself the
   * backend forgot. A document that it forgot goes even if the tenant stays. A tenant that stays
   * moves to the end of the scan order.
   */
  private reclaimTenant(forgot: Forgot): boolean {
    for (const tenantEntry of [...this.tenants.values()]) {
      // A tenant with a session is never asked about.
      if (tenantEntry.idle.size !== tenantEntry.documents.size) continue;
      for (const entry of [...tenantEntry.idle]) {
        const answer = forgot({ tenant: tenantEntry.ordinal, workbook: entry.ordinal });
        if (answer === null) return false;
        if (answer) this.dropDocument(entry);
        else this.rotateDocument(entry);
      }
      if (tenantEntry.documents.size === 0) {
        const answer = forgot({ tenant: tenantEntry.ordinal });
        if (answer === null) return false;
        if (answer) {
          this.tenants.delete(tenantEntry.identity);
          this.forgotten += 1;
          return true;
        }
      }
      // It stays: the next scan asks about other tenants first.
      this.tenants.delete(tenantEntry.identity);
      this.tenants.set(tenantEntry.identity, tenantEntry);
    }
    return false;
  }

  /** Moves an idle document to the end of both idle orders. */
  private rotateDocument(entry: DocumentEntry): void {
    this.idle.delete(entry);
    this.idle.add(entry);
    entry.tenant.idle.delete(entry);
    entry.tenant.idle.add(entry);
  }

  private dropDocument(entry: DocumentEntry): void {
    entry.tenant.documents.delete(entry.identity);
    this.idle.delete(entry);
    entry.tenant.idle.delete(entry);
    this.documentCount -= 1;
    this.forgotten += 1;
  }
}
