// Executed checks of the backend and upload calls through the edit facade (server task 2.3).
// `createWorkbookEditAccess` builds on the same `createWorkbookReadAccess` as the read facade, so
// the host upload factory (`parseOpen`), `ownerForgotten` and `isReleased` run on the same calls,
// and their records take the same subject IDs as the read facade checks (`subjects.ts`). The edit
// facade adds its own rules: an open needs a grant of `workbook.edit` and `workbook.read`, and the
// handle generation is the writer generation that the backend gives for the open.
//
// Each check builds the real edit facade over a small trusted edit backend. The backend drains
// each upload, counts each call that ran on it, and answers from fixed settings. A grant comes
// from the real host authority, with a fixed clock. No process starts, no write runs, and no file
// is written.
import { createHostAuthority } from '../../../../packages/server/src/authority/authority.ts';
import type { DocumentId } from '../../../../packages/server/src/authority/identity.ts';
import { createWorkbookEditAccess } from '../../../../packages/server/src/workbook-access/access.ts';
import type {
  BackendKey,
  BackendUpload,
  OwnerKey,
  WorkbookEditBackend,
} from '../../../../packages/server/src/workbook-access/types.ts';
import { code, runCase, type Observation } from '../supervisor/observe.ts';
import { loadedAddedIdentity } from './added-harness.ts';
import { ACCESS_RELEASE, OPEN_FACTORY, OWNER_FORGOTTEN } from './subjects.ts';

/** The harness identity of this family, taken when the module loads: the code that runs. */
export const EDIT_IDENTITY = loadedAddedIdentity('edit');

const HOUR_MS = 60 * 60 * 1000;
const NOW_MS = 1_000_000;
const UPLOAD_BYTES = 4;
/** The fixed writer generation of every open: 32 lowercase hexadecimal digits. */
export const WRITER_GENERATION = '0f1e2d3c4b5a69788796a5b4c3d2e1f0';

type Summary = { readonly bytes: number };

/** The answers of the trusted backend. A fault control changes one. */
export interface EditSteps {
  /** The answer of `ownerForgotten` for an owner with no session. */
  readonly forgets: boolean;
  /** The writer generation that the backend gives for an open. */
  readonly generation: string;
  /** True when `isReleased` reports the sessions that the backend released. */
  readonly reportsRelease: boolean;
}
export const REAL_STEPS: EditSteps = Object.freeze({
  forgets: true,
  generation: WRITER_GENERATION,
  reportsRelease: true,
});

/** The trusted edit backend. `released`: sessions that the backend released by itself. */
function editBackend(steps: EditSteps) {
  const n = { asks: 0, bound: 0, frozen: 0, releaseChecks: 0, closes: 0, writes: 0 };
  const released = new Set<number>();
  const keys: BackendKey[] = [];
  const backend: WorkbookEditBackend<Summary, unknown, unknown, unknown> = {
    parseRead: () => null,
    async open(key: BackendKey, upload: BackendUpload) {
      let bytes = 0;
      for await (const chunk of upload.chunks) bytes += chunk.byteLength;
      keys.push(key);
      return {
        ok: true,
        epoch: key.session,
        revision: 1,
        summary: { bytes },
        generation: steps.generation,
      } as never;
    },
    read: async () => ({ ok: false, failure: 'refused' }),
    async write() {
      n.writes += 1;
      return { ok: false, failure: 'refused' } as never;
    },
    async close() {
      n.closes += 1;
    },
  };
  backend.ownerForgotten = function (this: unknown, owner: OwnerKey) {
    n.asks += 1;
    if (this === backend) n.bound += 1;
    if (Object.isFrozen(owner)) n.frozen += 1;
    return steps.forgets;
  };
  backend.isReleased = function (this: unknown, key: BackendKey) {
    if (this === backend) n.releaseChecks += 1;
    return steps.reportsRelease && released.has(key.session);
  };
  return { backend, n, keys, released };
}

/** The edit facade over the trusted backend, with its host authority. */
function editFacade(steps: EditSteps, maxOwnerDocumentsPerTenant?: number) {
  let r = 0;
  const host = createHostAuthority({
    clock: { now: () => NOW_MS },
    random: () => `r${(r += 1).toString().padStart(6, '0')}`,
  });
  const b = editBackend(steps);
  const access = createWorkbookEditAccess<Summary, unknown, unknown, unknown>({
    host,
    backend: b.backend,
    ...(maxOwnerDocumentsPerTenant !== undefined && { limits: { maxOwnerDocumentsPerTenant } }),
  });
  /** A new document of a tenant, with a grant of `operations` on it. */
  const documentOf = (
    tenant: string,
    operations: readonly ('workbook.read' | 'workbook.edit')[] = ['workbook.edit', 'workbook.read']
  ) => {
    const document = host.registerDocument(tenant);
    if (!document.ok) throw new Error('document');
    const grant = host.issueGrant({
      tenant,
      principal: 'user-1',
      scope: { document: document.value, operations: [...operations] },
      expiresAt: NOW_MS + HOUR_MS,
    });
    if (!grant.ok) throw new Error('grant');
    return { tenant, document: document.value as DocumentId, token: grant.value.token };
  };
  type Doc = ReturnType<typeof documentOf>;
  /** An upload whose factory counts its calls and the calls that ran on the upload object. */
  const upload = () => {
    const f = { calls: 0, bound: 0 };
    const chunks = {
      [Symbol.asyncIterator](this: unknown) {
        f.calls += 1;
        if (this === chunks) f.bound += 1;
        let sent = false;
        return {
          next: async () =>
            sent
              ? { done: true as const, value: undefined }
              : ((sent = true), { done: false as const, value: new Uint8Array(UPLOAD_BYTES) }),
          return: async () => ({ done: true as const, value: undefined }),
        };
      },
    };
    return { f, chunks };
  };
  const open = (doc: Doc, chunks: AsyncIterable<Uint8Array> = upload().chunks) =>
    access.open({
      token: doc.token,
      tenant: doc.tenant,
      principal: 'user-1',
      document: doc.document,
      upload: { declaredBytes: UPLOAD_BYTES, chunks },
    });
  return { access, b, documentOf, open, upload, end: () => access.dispose() };
}

const resultOf = (r: { ok: boolean; failure?: string }) => (r.ok ? 'ok' : (r.failure ?? 'failed'));

/** An edit open calls the host factory once, on its own object, and carries the writer generation. */
async function factoryBound(steps: EditSteps): Promise<string> {
  const f = editFacade(steps);
  try {
    const up = f.upload();
    const opened = await f.open(f.documentOf('tenant-a'), up.chunks);
    return code([
      ['open', resultOf(opened)],
      ['calls', up.f.calls],
      ['bound', up.f.bound],
      ['gen', opened.ok && opened.value.handle.generation === WRITER_GENERATION ? 'writer' : 'no'],
    ]);
  } finally {
    await f.end();
  }
}

/** Control: a grant of `workbook.read` alone is refused at admission, before the factory runs. */
async function readGrantOnly(steps: EditSteps): Promise<string> {
  const f = editFacade(steps);
  try {
    const up = f.upload();
    const opened = await f.open(f.documentOf('tenant-a', ['workbook.read']), up.chunks);
    return code([
      ['open', resultOf(opened)],
      ['calls', up.f.calls],
      ['backend', f.b.keys.length],
    ]);
  } finally {
    await f.end();
  }
}

/** One document per tenant: a second document asks for the closed first one once, and opens. */
async function ownerForgot(steps: EditSteps): Promise<string> {
  const f = editFacade(steps, 1);
  try {
    const first = await f.open(f.documentOf('tenant-a'));
    if (first.ok) await f.access.close(first.value.handle);
    const second = await f.open(f.documentOf('tenant-a'));
    return code([
      ['open', resultOf(second)],
      ['asks', f.b.n.asks],
      ['bound', f.b.n.bound],
      ['frozen', f.b.n.frozen === f.b.n.asks ? 'yes' : 'no'],
      ['forgot', f.access.counters().ownersForgotten],
    ]);
  } finally {
    await f.end();
  }
}

/** Control: a backend that holds the first owner keeps the slot: the second document is refused. */
async function ownerKept(steps: EditSteps): Promise<string> {
  const f = editFacade({ ...steps, forgets: false }, 1);
  try {
    const first = await f.open(f.documentOf('tenant-a'));
    if (first.ok) await f.access.close(first.value.handle);
    const second = await f.open(f.documentOf('tenant-a'));
    return code([
      ['open', resultOf(second)],
      ['asks', f.b.n.asks],
      ['forgot', f.access.counters().ownersForgotten],
    ]);
  } finally {
    await f.end();
  }
}

/** A session that the backend released: the close confirms it and calls no backend close. */
async function releasedClose(steps: EditSteps): Promise<string> {
  const f = editFacade(steps);
  try {
    const opened = await f.open(f.documentOf('tenant-a'));
    if (!opened.ok) return code([['open', resultOf(opened)]]);
    const key = f.b.keys.at(-1);
    if (key) f.b.released.add(key.session);
    const closed = await f.access.close(opened.value.handle);
    const c = f.access.counters();
    return code([
      ['close', resultOf(closed)],
      ['checks', f.b.n.releaseChecks],
      ['conf', c.releasesConfirmed],
      ['closes', f.b.n.closes],
    ]);
  } finally {
    await f.end();
  }
}

/** Control: a session that the backend holds: the check answers no, and the backend closes it. */
async function heldClose(steps: EditSteps): Promise<string> {
  const f = editFacade(steps);
  try {
    const opened = await f.open(f.documentOf('tenant-a'));
    if (!opened.ok) return code([['open', resultOf(opened)]]);
    const closed = await f.access.close(opened.value.handle);
    const c = f.access.counters();
    return code([
      ['close', resultOf(closed)],
      ['checks', f.b.n.releaseChecks],
      ['conf', c.releasesConfirmed],
      ['closes', f.b.n.closes],
    ]);
  } finally {
    await f.end();
  }
}

export interface EditCase {
  readonly id: string;
  readonly check: string;
  readonly role: Observation['role'];
  readonly expected: string;
  readonly body: (steps: EditSteps) => Promise<string>;
}

const E = 'workbook-read.edit-facade';

export const EDIT_CASES: readonly EditCase[] = [
  {
    id: OPEN_FACTORY,
    check: `${E}.factory.active.bound`,
    role: 'positive',
    expected: 'open-ok.calls-1.bound-1.gen-writer',
    body: factoryBound,
  },
  {
    id: OPEN_FACTORY,
    check: `${E}.factory.active.read-grant`,
    role: 'control',
    expected: 'open-operation-not-granted.calls-0.backend-0',
    body: readGrantOnly,
  },
  {
    id: OWNER_FORGOTTEN,
    check: `${E}.owner.active.forgot`,
    role: 'positive',
    expected: 'open-ok.asks-1.bound-1.frozen-yes.forgot-1',
    body: ownerForgot,
  },
  {
    id: OWNER_FORGOTTEN,
    check: `${E}.owner.active.kept`,
    role: 'control',
    expected: 'open-limit-exceeded.asks-1.forgot-0',
    body: ownerKept,
  },
  {
    id: ACCESS_RELEASE,
    check: `${E}.release.active.released-close`,
    role: 'positive',
    expected: 'close-session-released.checks-1.conf-1.closes-0',
    body: releasedClose,
  },
  {
    id: ACCESS_RELEASE,
    check: `${E}.release.active.held-close`,
    role: 'control',
    expected: 'close-ok.checks-1.conf-0.closes-1',
    body: heldClose,
  },
];

/** Runs the edit facade checks. A fault control passes other steps or a subset of the cases. */
export async function editChecks(
  steps: EditSteps = REAL_STEPS,
  cases: readonly EditCase[] = EDIT_CASES
): Promise<Observation[]> {
  const out: Observation[] = [];
  for (const k of cases)
    out.push(
      await runCase({
        id: k.id,
        check: k.check,
        adapter: 'server',
        state: 'active',
        role: k.role,
        input: {
          harness: 'edit-facade-trusted-backend',
          source: EDIT_IDENTITY.digest,
          uploadBytes: UPLOAD_BYTES,
          check: k.check,
        },
        expected: k.expected,
        run: () => k.body(steps),
      })
    );
  return out;
}
