// Executed checks of the abort listeners of the save access facade (server task 2.4; design
// section 5, "Save and recovery"; sections 7 and 8 for delivery). Each check attaches the
// production facade (`attachWorkbookEdits`) to the real supervisor of the writer host of the
// server tests (`supervisor/__tests__/writer-host.ts`: the production writer handlers inside the
// capsule of the fake executor, a memory region store and a manual clock), with the real host
// authority of the authority test fixture. No worker process, file or timer of the host is used.
// Only the small synthetic workbook of the writer host, saved at revision 1.
//
// The four listeners: the save path (`createSavePath`) listens to the session signal (a close)
// and to the save signal, and aborts the signal that it passes to the supervisor. The copy
// delivery (`deliverCopy` of the facade) listens to the same two, and ends the copy with
// `session-closed` or `cancelled`. All four stay until the copy ends. The save signal is the
// facade's own join of the host signal (`AbortSignal.any` in `parseSave`): the host signal itself
// holds no listener (`listen` and `after` count them, and any one is a leak), and its abort reaches
// the two listeners only through the join.
//
// States, per listener: `active` aborts (or closes) while the copy waits; `inactive` aborts after
// the copy was read to its end; `reopened` does it on the copy of a second save of the session;
// `disposed` aborts after the host released the copy. The counts are read outside the code under
// check: the listeners on the host signal (`getEventListeners`), whether the signal that
// the supervisor received was aborted, and the refusal that the copy reports.
import { fixture } from '../../../../packages/server/src/authority/__tests__/support.ts';
import type { HostAuthority } from '../../../../packages/server/src/authority/authority.ts';
import type { DocumentOperation } from '../../../../packages/server/src/authority/types.ts';
import {
  input,
  writerBook,
  writerHost,
} from '../../../../packages/server/src/supervisor/__tests__/writer-host.ts';
import type { SaveRequest } from '../../../../packages/server/src/supervisor/save-types.ts';
import type { WorkbookSupervisor } from '../../../../packages/server/src/supervisor/supervisor.ts';
import type { SavedCopy } from '../../../../packages/server/src/workbook-access/copy-types.ts';
import { CopyDeliveryError } from '../../../../packages/server/src/workbook-access/delivered-copy.ts';
import {
  attachWorkbookEdits,
  type WorkbookEdits,
} from '../../../../packages/server/src/workbook-access/supervised-edits.ts';
import type { ReadSessionHandle } from '../../../../packages/server/src/workbook-access/types.ts';
import { abortListeners, code, runCase, type Observation } from '../supervisor/observe.ts';
import { loadedIdentity } from './harness.ts';
import { COPY_SESSION, COPY_SIGNAL, PATH_SESSION, PATH_SIGNAL } from './subjects.ts';

/** The harness identity of this family, taken when the module loads: the code that runs. */
export const FACADE_IDENTITY = loadedIdentity('facade');

const OPERATIONS: readonly DocumentOperation[] = [
  'workbook.read',
  'workbook.edit',
  'output.deliver',
];

/** One writer host with the facade attached, and the save requests that reach the supervisor. */
async function facade() {
  const host = writerHost();
  const f = fixture();
  const requests: SaveRequest[] = [];
  const supervisor = new Proxy(host.supervisor, {
    get(target, member) {
      if (member === 'save')
        return (r: SaveRequest) => {
          requests.push(r);
          return target.save(r);
        };
      const value = Reflect.get(target, member, target) as unknown;
      return typeof value === 'function' ? value.bind(target) : value;
    },
  }) as WorkbookSupervisor;
  const access: WorkbookEdits = attachWorkbookEdits(f.authority as HostAuthority, supervisor);
  const token = f.grant(f.a, { operations: [...OPERATIONS] });
  const opened = await host.settle(
    access.open({
      token,
      tenant: f.a.tenant,
      principal: 'user-1',
      document: f.a.document,
      upload: input(writerBook()),
    })
  );
  if (!opened.ok) throw new Error('the session does not open');
  const handle: ReadSessionHandle = opened.value.handle;
  const save = async (signal: AbortSignal) => {
    const r = await host.settle(
      access.save(handle, token, {
        kind: 'plain',
        unattended: false,
        revision: 1,
        maxOutputBytes: 4096,
        signal,
      })
    );
    if (!r.ok) throw new Error('the save is refused');
    return r.value;
  };
  /** Reads a copy to its end: `complete`, or the failure that ended it. */
  const pull = async (copy: SavedCopy): Promise<string> => {
    const it = copy.chunks[Symbol.asyncIterator]();
    try {
      for (let i = 0; i < 64; i += 1) if ((await host.settle(it.next())).done) return 'complete';
      return 'too-long';
    } catch (error) {
      return error instanceof CopyDeliveryError ? error.failure : 'failed';
    }
  };
  /** Closes the session and the supervisor: `clean` when no save, grant, slot or job is left. */
  const end = async (): Promise<string> => {
    await host.settle(access.close(handle));
    const saves = access.counters().saves;
    const report = await host.settle(host.supervisor.close());
    const r = host.supervisor.counters().residency;
    const clean =
      saves?.savesActive === 0 &&
      f.authority.counters().activeDecisions === 0 &&
      r.savesGranted === r.savesReleased &&
      report.heldSlots === 0 &&
      report.jobsCancelled === 0;
    return clean ? 'clean' : 'held';
  };
  return { host, f, access, handle, token, requests, save, pull, end };
}

type Facade = Awaited<ReturnType<typeof facade>>;

/** The steps of a check. A fault control substitutes one with a harness-only defect. */
export interface FacadeSteps {
  /** Aborts the host signal of a save. */
  abort(controller: AbortController): void;
  /** Closes the session of the facade. */
  close(s: Facade): void;
}
export const REAL_STEPS: FacadeSteps = Object.freeze({
  abort: (controller: AbortController) => controller.abort(),
  close: (s: Facade) => void s.host.settle(s.access.close(s.handle)),
});

/** The signal that the last save passed to the supervisor: `aborted` or `live`. */
const passed = (s: Facade) => (s.requests.at(-1)?.signal.aborted ? 'aborted' : 'live');
/** The refusal that a copy reports, or `none`. */
const refusal = (copy: SavedCopy) => copy.refusal()?.failure ?? 'none';

/** A whole first save of the session: `complete` when its copy was read to its end. */
async function firstSave(s: Facade): Promise<string> {
  return s.pull(await s.save(new AbortController().signal));
}

/** While the copy waits: `how` ends it by the host signal, by a close, or by a revocation. */
async function inDelivery(
  steps: FacadeSteps,
  how: 'abort' | 'close' | 'revoke',
  second: boolean
): Promise<string> {
  const s = await facade();
  if (second) {
    const first = await firstSave(s);
    if (first !== 'complete') return code([['first', first]]);
  }
  const ctl = new AbortController();
  const copy = await s.save(ctl.signal);
  const listen = abortListeners(ctl.signal).length;
  if (how === 'abort') steps.abort(ctl);
  else if (how === 'close') steps.close(s);
  else s.f.authority.revokeGrant(s.token);
  // A revocation ends the copy at its next pull.
  const p = how === 'revoke' ? await s.pull(copy) : 'none';
  await s.host.advance(100);
  return code([
    ['listen', listen],
    ['req', passed(s)],
    ['copy', p === 'none' ? refusal(copy) : p],
    ['after', abortListeners(ctl.signal).length],
    ['end', await s.end()],
  ]);
}

/** The copy is read to its end (`read`) or released by the host (`release`), then aborted late. */
async function lateAbort(steps: FacadeSteps, first: 'read' | 'release'): Promise<string> {
  const s = await facade();
  const ctl = new AbortController();
  const copy = await s.save(ctl.signal);
  if (first === 'read') {
    const p = await s.pull(copy);
    if (p !== 'complete') return code([['pull', p]]);
  } else await s.host.settle(copy.release());
  const after = abortListeners(ctl.signal).length;
  steps.abort(ctl);
  steps.close(s);
  await s.host.advance(100);
  return code([
    [first === 'read' ? 'pull' : 'copy', first === 'read' ? 'complete' : 'released'],
    ['after', after],
    ['req', passed(s)],
    ['refusal', refusal(copy)],
    ['end', await s.end()],
  ]);
}

export interface FacadeCase {
  readonly check: string;
  readonly ids: readonly (readonly [string, Observation['state']])[];
  readonly role: Observation['role'];
  readonly expected: string;
  readonly body: (steps: FacadeSteps) => Promise<string>;
}

const F = 'workbook-save.facade';
const ALL = [PATH_SESSION, PATH_SIGNAL, COPY_SESSION, COPY_SIGNAL];
const at = (state: Observation['state'], ids: readonly string[] = ALL) =>
  ids.map((id) => [id, state] as const);

// Each outcome is counted by hand. While a copy waits, the host signal holds no listener: the save
// path and the copy delivery listen to the facade's join of it. A reopened case first saves and reads one whole copy, and it
// ends with `first-<code>` when that copy is not complete.
export const FACADE_CASES: readonly FacadeCase[] = [
  {
    // The host abort ends the copy as `cancelled` and aborts the signal of the supervisor.
    check: `${F}.abort-delivery`,
    ids: at('active', [PATH_SIGNAL, COPY_SIGNAL]),
    role: 'positive',
    expected: 'listen-0.req-aborted.copy-cancelled.after-0.end-clean',
    body: (steps) => inDelivery(steps, 'abort', false),
  },
  {
    // The close ends the copy as `session-closed` and aborts the signal of the supervisor.
    check: `${F}.close-delivery`,
    ids: at('active', [PATH_SESSION, COPY_SESSION]),
    role: 'positive',
    expected: 'listen-0.req-aborted.copy-session-closed.after-0.end-clean',
    body: (steps) => inDelivery(steps, 'close', false),
  },
  {
    // A whole copy: every listener is gone, and the late abort and close change nothing.
    check: `${F}.late-abort`,
    ids: at('inactive'),
    role: 'positive',
    expected: 'pull-complete.after-0.req-live.refusal-none.end-clean',
    body: (steps) => lateAbort(steps, 'read'),
  },
  {
    check: `${F}.reopened-abort`,
    ids: at('reopened', [PATH_SIGNAL, COPY_SIGNAL]),
    role: 'positive',
    expected: 'listen-0.req-aborted.copy-cancelled.after-0.end-clean',
    body: (steps) => inDelivery(steps, 'abort', true),
  },
  {
    check: `${F}.reopened-close`,
    ids: at('reopened', [PATH_SESSION, COPY_SESSION]),
    role: 'positive',
    expected: 'listen-0.req-aborted.copy-session-closed.after-0.end-clean',
    body: (steps) => inDelivery(steps, 'close', true),
  },
  {
    // The host released the copy: it ended as `cancelled`, every listener is gone, and the late
    // abort and close change nothing: the signal of the supervisor stays live.
    check: `${F}.released-abort`,
    ids: at('disposed'),
    role: 'positive',
    expected: 'copy-released.after-0.req-live.refusal-cancelled.end-clean',
    body: (steps) => lateAbort(steps, 'release'),
  },
  {
    // Control: a revocation ends the copy at its pull, with no abort of either signal.
    check: `${F}.revoked-delivery`,
    ids: at('active'),
    role: 'control',
    expected: 'listen-0.req-live.copy-revoked.after-0.end-clean',
    body: (steps) => inDelivery(steps, 'revoke', false),
  },
];

/** Runs the facade checks. A fault control passes other steps or a subset of the cases. */
export async function facadeChecks(
  steps: FacadeSteps = REAL_STEPS,
  cases: readonly FacadeCase[] = FACADE_CASES
): Promise<Observation[]> {
  const out: Observation[] = [];
  for (const k of cases)
    for (const [id, state] of k.ids)
      out.push(
        await runCase({
          id,
          check: k.check,
          adapter: 'server',
          state,
          role: k.role,
          input: {
            harness: 'save-access-writer-host',
            source: FACADE_IDENTITY.digest,
            check: k.check,
          },
          expected: k.expected,
          run: () => k.body(steps),
        })
      );
  return out;
}
