// Executed checks of the facade's owner release call (server task 2.2, design sections 2 and 6):
// when an owner table is full, `createWorkbookReadAccess` asks the backend `ownerForgotten` for
// owners without a session, on the backend, with a frozen copy of the owner key, at most
// `RECLAIM_CHECKS` times for one open. Only `true` lets the facade drop the owner.
//
// Each check builds the real facade with lowered owner limits over a small trusted backend. The
// backend drains each upload, opens and closes an opaque session of a real `WorkbookSupervisor`
// over the in-process fake executor of the supervisor tests, and forwards `ownerForgotten` to
// the supervisor: the supervisor's owner and ledger gates give the answer. The backend counts the
// calls that ran on it and the keys that it got frozen. A grant comes from the real host
// authority, with a fixed clock. No process starts, and no file is written.
import { createHostAuthority } from '../../../../packages/server/src/authority/authority.ts';
import type { DocumentId } from '../../../../packages/server/src/authority/identity.ts';
import { harness } from '../../../../packages/server/src/supervisor/__tests__/fakes.ts';
import type { WorkbookSupervisor } from '../../../../packages/server/src/supervisor/supervisor.ts';
import { createWorkbookReadAccess } from '../../../../packages/server/src/workbook-access/access.ts';
import type { WorkbookAccessLimits } from '../../../../packages/server/src/workbook-access/limits.ts';
import { RECLAIM_CHECKS } from '../../../../packages/server/src/workbook-access/ordinals.ts';
import type {
  BackendKey,
  BackendUpload,
  OwnerKey,
  WorkbookReadBackend,
} from '../../../../packages/server/src/workbook-access/types.ts';
import { code } from '../supervisor/observe.ts';

const HOUR_MS = 60 * 60 * 1000;
const NOW_MS = 1_000_000;
const UPLOAD_BYTES = 4;
const PUMP_ROUNDS = 20;
const PUMP_STEP_MS = 50;
/** A session ordinal of the supervisor that the facade never mints in these checks. */
const DIRECT_SESSION = 9_000;

type Summary = { readonly bytes: number };

/** How the backend answers `ownerForgotten`. A fault control drops the supervisor's answer. */
export type OwnerAnswer = (supervisor: WorkbookSupervisor | null, owner: OwnerKey) => boolean;
export const realAnswer: OwnerAnswer = (supervisor, owner) =>
  supervisor !== null && supervisor.ownerForgotten(owner);

/**
 * The trusted backend. `withCheck` false gives a backend without `ownerForgotten`. With no
 * supervisor, an open and a close only drain and count.
 */
function ownerBackend(
  supervisor: WorkbookSupervisor | null,
  answer: OwnerAnswer,
  withCheck: boolean,
  pump: () => Promise<void>
) {
  const n = { asks: 0, bound: 0, frozen: 0 };
  const keys: BackendKey[] = [];
  const backend: WorkbookReadBackend<Summary, unknown, unknown> = {
    parseRead: () => null,
    async open(key: BackendKey, upload: BackendUpload) {
      let bytes = 0;
      for await (const chunk of upload.chunks) bytes += chunk.byteLength;
      if (supervisor !== null) {
        const opening = supervisor.open({
          tenant: key.tenant,
          workbook: key.workbook,
          session: key.session,
        });
        await pump();
        if (!(await opening).ok) return { ok: false, failure: 'worker' };
      }
      keys.push(key);
      return { ok: true, epoch: key.session, revision: 1, summary: { bytes } };
    },
    read: async () => ({ ok: false, failure: 'refused' }),
    async close(key: BackendKey) {
      if (supervisor === null) return;
      const closing = supervisor.closeSession(key.session);
      await pump();
      await closing;
    },
  };
  if (withCheck)
    backend.ownerForgotten = function (this: unknown, owner: OwnerKey) {
      n.asks += 1;
      if (this === backend) n.bound += 1;
      if (Object.isFrozen(owner)) n.frozen += 1;
      return answer(supervisor, owner);
    };
  return { backend, n, keys };
}

/** A facade with lowered owner limits, its authority and its supervisor. */
function facade(
  limits: Partial<WorkbookAccessLimits>,
  options: { supervised?: boolean; withCheck?: boolean; answer?: OwnerAnswer } = {}
) {
  let r = 0;
  const host = createHostAuthority({
    clock: { now: () => NOW_MS },
    random: () => `r${(r += 1).toString().padStart(6, '0')}`,
  });
  // A trusted handoff that confirms each release: no acknowledged edit exists in these runs.
  const h =
    options.supervised === false
      ? null
      : harness(undefined, { handoff: async () => ({ kind: 'handed-off' as const }) });
  const pump = async () => {
    if (h === null) return;
    for (let i = 0; i < PUMP_ROUNDS; i++) await h.advance(PUMP_STEP_MS);
  };
  const b = ownerBackend(
    h?.supervisor ?? null,
    options.answer ?? realAnswer,
    options.withCheck ?? true,
    pump
  );
  const access = createWorkbookReadAccess<Summary, unknown, unknown>({
    host,
    backend: b.backend,
    limits,
  });
  /** A new document of a tenant, with a read grant on it. */
  const documentOf = (tenant: string) => {
    const document = host.registerDocument(tenant);
    if (!document.ok) throw new Error('document');
    const grant = host.issueGrant({
      tenant,
      principal: 'user-1',
      scope: { document: document.value, operations: ['workbook.read'] },
      expiresAt: NOW_MS + HOUR_MS,
    });
    if (!grant.ok) throw new Error('grant');
    return { tenant, document: document.value as DocumentId, token: grant.value.token };
  };
  type Doc = ReturnType<typeof documentOf>;
  const open = (doc: Doc) =>
    access.open({
      token: doc.token,
      tenant: doc.tenant,
      principal: 'user-1',
      document: doc.document,
      upload: {
        declaredBytes: UPLOAD_BYTES,
        chunks: (async function* () {
          yield new Uint8Array(UPLOAD_BYTES);
        })(),
      },
    });
  /** Opens and closes a document; gives the backend key of the session, or null. */
  const cycle = async (doc: Doc) => {
    const opened = await open(doc);
    if (!opened.ok) return null;
    await access.close(opened.value.handle);
    return b.keys.at(-1) ?? null;
  };
  const end = async () => {
    await access.dispose();
    if (h !== null) await h.supervisor.close();
  };
  return { access, h, b, documentOf, open, cycle, end };
}

const resultOf = (r: { ok: boolean; failure?: string }) => (r.ok ? 'ok' : (r.failure ?? 'failed'));

/**
 * One document per tenant: a second document asks for the closed first one once, on the backend,
 * with a frozen key. The supervisor holds nothing of it, so it forgets it, and the second document
 * opens under the same tenant ordinal with a new document ordinal.
 */
export async function ownerForgot(answer: OwnerAnswer = realAnswer) {
  const f = facade({ maxOwnerDocumentsPerTenant: 1 }, { answer });
  try {
    const first = await f.cycle(f.documentOf('tenant-a'));
    const second = await f.open(f.documentOf('tenant-a'));
    const key = f.b.keys.at(-1);
    const c = f.access.counters();
    if (!second.ok)
      return code([
        ['open', resultOf(second)],
        ['asks', f.b.n.asks],
        ['forgot', c.ownersForgotten],
      ]);
    return code([
      ['open', resultOf(second)],
      ['asks', f.b.n.asks],
      ['bound', f.b.n.bound],
      ['frozen', f.b.n.frozen === f.b.n.asks ? 'yes' : 'no'],
      ['forgot', c.ownersForgotten],
      ['tenant', key?.tenant === first?.tenant ? 'same' : 'other'],
      ['doc', key?.workbook !== first?.workbook ? 'new' : 'same'],
    ]);
  } finally {
    await f.end();
  }
}

/**
 * The owner's identity is held in the supervisor: a session with the same owner ordinals,
 * opened past the facade, keeps the supervisor from forgetting it. The second document is refused;
 * once that session closes, the same open asks again and goes through.
 */
export async function ownerHeld(answer: OwnerAnswer = realAnswer) {
  const f = facade({ maxOwnerDocumentsPerTenant: 1 }, { answer });
  try {
    const first = await f.cycle(f.documentOf('tenant-a'));
    if (first === null || f.h === null) return code([['first', 'refused']]);
    const direct = f.h.supervisor.open({
      tenant: first.tenant,
      workbook: first.workbook,
      session: DIRECT_SESSION,
    });
    await f.h.advance(PUMP_STEP_MS);
    if (!(await direct).ok) return code([['direct', 'refused']]);
    const doc = f.documentOf('tenant-a');
    const held = await f.open(doc);
    const closing = f.h.supervisor.closeSession(DIRECT_SESSION);
    await f.h.advance(PUMP_STEP_MS);
    await closing;
    const then = await f.open(doc);
    const c = f.access.counters();
    return code([
      ['first', resultOf(held)],
      ['then', resultOf(then)],
      ['asks', f.b.n.asks],
      ['forgot', c.ownersForgotten],
      ['refused', c.ownerRefusals],
    ]);
  } finally {
    await f.end();
  }
}

/**
 * One tenant in the table: a competitor tenant with its own grant is refused while the first
 * tenant has a session, and nothing is asked. After the close, the facade asks for the first
 * tenant's document and then the tenant, and the competitor opens under a new tenant ordinal.
 */
export async function ownerCompetitor(answer: OwnerAnswer = realAnswer) {
  const f = facade({ maxOwnerTenants: 1 }, { answer });
  try {
    const held = await f.open(f.documentOf('tenant-a'));
    if (!held.ok) return code([['first', 'refused']]);
    const firstKey = f.b.keys.at(-1);
    const rival = f.documentOf('tenant-b');
    const busy = await f.open(rival);
    const quiet = f.b.n.asks;
    await f.access.close(held.value.handle);
    const opened = await f.open(rival);
    const key = f.b.keys.at(-1);
    if (!opened.ok)
      return code([
        ['busy', resultOf(busy)],
        ['open', resultOf(opened)],
        ['asks', f.b.n.asks],
      ]);
    return code([
      ['busy', resultOf(busy)],
      ['quiet', quiet],
      ['open', resultOf(opened)],
      ['asks', f.b.n.asks],
      ['forgot', f.access.counters().ownersForgotten],
      ['tenant', key?.tenant !== firstKey?.tenant ? 'new' : 'same'],
    ]);
  } finally {
    await f.end();
  }
}

/** A backend without `ownerForgotten`: nothing is asked, and the second document is refused. */
export async function ownerNoCheck() {
  const f = facade({ maxOwnerDocumentsPerTenant: 1 }, { withCheck: false });
  try {
    await f.cycle(f.documentOf('tenant-a'));
    const second = await f.open(f.documentOf('tenant-a'));
    const c = f.access.counters();
    return code([
      ['open', resultOf(second)],
      ['asks', f.b.n.asks],
      ['forgot', c.ownersForgotten],
      ['refused', c.ownerRefusals],
    ]);
  } finally {
    await f.end();
  }
}

/**
 * The bound of one open: with `RECLAIM_CHECKS + 1` idle documents that the backend remembers, one
 * more open asks exactly `RECLAIM_CHECKS` of them, then is refused. No supervisor: the answer is
 * always "remembers".
 */
export async function ownerBound() {
  const limit = RECLAIM_CHECKS + 1;
  const f = facade({ maxOwnerDocuments: limit }, { supervised: false, answer: () => false });
  try {
    // Two tenants, so the per-tenant limit is not the one that applies.
    for (let i = 0; i < limit; i++)
      await f.cycle(f.documentOf(i % 2 === 0 ? 'tenant-a' : 'tenant-b'));
    const docs = f.access.counters().ownerDocuments;
    const extra = await f.open(f.documentOf('tenant-a'));
    return code([
      ['docs', docs === limit ? 'full' : 'other'],
      ['open', resultOf(extra)],
      ['asks', f.b.n.asks === RECLAIM_CHECKS ? 'bound' : 'other'],
      ['forgot', f.access.counters().ownersForgotten],
    ]);
  } finally {
    await f.end();
  }
}
