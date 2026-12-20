// Executed checks of the disposal of the result ledger (server task 2.4; design section 5 of the
// change `server-workbook-calculation`). Each check uses the result ledger test host of the server
// (`workbook-results/__tests__/results-fixtures.ts`): a real writer over a small synthetic
// workbook, and a real ledger over its committed view. No evaluator or worker runs.
//
// `dispose` closes the ledger: a running run ends as fenced, no ticket can publish, and no save
// can pin the committed revision. States of the route: `active` disposes a ledger with a running
// run; `disposed` disposes it again. The controls run the same steps without a disposal, or move
// the lease to another worker of this process, which fences the run but keeps the ledger open.
//
// A save of the session after the disposal is refused as closed, before the save policy decides:
// a closed ledger offers no action. The save copy reads no byte of the writer then.
import type { ResultLedger } from '../../../../packages/server/src/workbook-results/ledger.ts';
import { totals } from '../../../../packages/server/src/workbook-results/__tests__/results-fixtures.ts';
import { saveWorkbookCopy } from '../../../../packages/server/src/workbook-save/save-copy.ts';
import { code, runCase, type Observation } from '../supervisor/observe.ts';
import { loadedIdentity } from './harness.ts';
import { SUM, session } from './save-checks.ts';
import { LEDGER_DISPOSE } from './subjects.ts';

/** The harness identity of this family, taken when the module loads: the code that runs. */
export const LEDGER_IDENTITY = loadedIdentity('ledger');

/** How a check ends the ledger. A fault control substitutes a step with a defect. */
export type DisposeStep = (ledger: ResultLedger) => void;
export const realDispose: DisposeStep = (ledger) => ledger.dispose();

const short = (r: { ok: boolean; code?: string }) => (r.ok ? 'ok' : (r.code ?? 'refused'));

/** A ledger with a running run of the committed revision, and its ticket. */
function running() {
  const { w, ledger } = session();
  const asked = ledger.request();
  if (!asked.ok) throw new Error('the request is refused');
  const begun = ledger.begin();
  if (!begun.ok) throw new Error('the run does not begin');
  return { w, ledger, ticket: begun.ticket };
}

/** Dispose with a running run: the run is fenced, it cannot publish, and no save can pin. */
async function disposeRunning(end: DisposeStep): Promise<string> {
  const { ledger, ticket } = running();
  const pin = ledger.savePin();
  end(ledger);
  const check = ledger.check(ticket);
  // The stage and the publish of the fenced ticket must both refuse. The code keeps 64 characters,
  // so it names the check of the ticket, which gives the reason of both refusals.
  if (ledger.stage(ticket, totals(SUM)).ok) return code([['stage', 'ok']]);
  if (ledger.publish(ticket).ok) return code([['publish', 'ok']]);
  return code([
    ['check', check],
    ['pin', ledger.savePin() === null ? 'none' : 'held'],
    ['verify', pin ? ledger.verifySave(pin) : 'none'],
    ['fenced', ledger.counters().superseded],
  ]);
}

/** Dispose, then save: the save is refused as closed before any decision. */
async function disposeThenSave(end: DisposeStep): Promise<string> {
  const { w, ledger } = running();
  end(ledger);
  let reads = 0;
  const source = {
    view: () => (reads++, w.view()),
    checkpoint: () => (reads++, w.checkpoint()),
  };
  const r = saveWorkbookCopy(source, ledger, { kind: 'plain', unattended: false });
  const why = r.ok ? 'saved' : r.stage === 'decision' ? r.decision.action : r.code;
  return code([
    ['stage', r.ok ? 'none' : r.stage],
    ['why', why],
    ['reads', reads],
  ]);
}

/** Dispose twice: the second call ends nothing more. */
async function disposeTwice(end: DisposeStep): Promise<string> {
  const { ledger, ticket } = running();
  end(ledger);
  end(ledger);
  return code([
    ['check', ledger.check(ticket)],
    ['begin', short(ledger.begin())],
    ['state', ledger.status().state],
    ['fenced', ledger.counters().superseded],
  ]);
}

/** Control: no disposal: the run stages and publishes, and a save can pin the revision. */
async function openLedger(): Promise<string> {
  const { ledger, ticket } = running();
  const check = ledger.check(ticket);
  if (!ledger.stage(ticket, totals(SUM)).ok) return code([['stage', 'refused']]);
  const published = ledger.publish(ticket);
  const pin = ledger.savePin();
  return code([
    ['check', check],
    ['publish', short(published)],
    ['pin', pin === null ? 'none' : 'held'],
    ['verify', pin ? ledger.verifySave(pin) : 'none'],
    ['fenced', ledger.counters().superseded],
  ]);
}

/** Control: a new lease of this worker fences the run; the ledger stays open. */
async function leaseHeld(): Promise<string> {
  const { ledger, ticket } = running();
  const moved = ledger.lease(2, true);
  return code([
    ['lease', short(moved)],
    ['check', ledger.check(ticket)],
    ['publish', short(ledger.publish(ticket))],
    ['state', ledger.status().state],
  ]);
}

export interface LedgerCase {
  readonly check: string;
  readonly state: 'active' | 'disposed';
  readonly role: Observation['role'];
  readonly expected: string;
  readonly body: (end: DisposeStep) => Promise<string>;
}

const L = 'workbook-save.ledger.dispose';

export const LEDGER_CASES: readonly LedgerCase[] = [
  {
    // One running run, fenced once.
    check: `${L}.active.running`,
    state: 'active',
    role: 'positive',
    expected: 'check-closed.pin-none.verify-closed.fenced-1',
    body: disposeRunning,
  },
  {
    // The save stops at the closed ledger: no view or checkpoint read.
    check: `${L}.active.save-closed`,
    state: 'active',
    role: 'positive',
    expected: 'stage-pin.why-closed.reads-0',
    body: disposeThenSave,
  },
  {
    check: `${L}.disposed.twice`,
    state: 'disposed',
    role: 'positive',
    expected: 'check-closed.begin-closed.state-closed.fenced-1',
    body: disposeTwice,
  },
  {
    check: `${L}.active.open`,
    state: 'active',
    role: 'control',
    expected: 'check-live.publish-ok.pin-held.verify-ok.fenced-0',
    body: () => openLedger(),
  },
  {
    check: `${L}.active.lease-held`,
    state: 'active',
    role: 'control',
    expected: 'lease-ok.check-wrong-lease.publish-wrong-lease.state-open',
    body: () => leaseHeld(),
  },
];

/** Runs the ledger checks. A fault control passes another dispose step or a subset. */
export async function ledgerChecks(
  end: DisposeStep = realDispose,
  cases: readonly LedgerCase[] = LEDGER_CASES
): Promise<Observation[]> {
  const out: Observation[] = [];
  for (const k of cases)
    out.push(
      await runCase({
        id: LEDGER_DISPOSE,
        check: k.check,
        adapter: 'core',
        state: k.state,
        role: k.role,
        input: { harness: 'ledger-host', source: LEDGER_IDENTITY.digest, check: k.check },
        expected: k.expected,
        run: () => k.body(end),
      })
    );
  return out;
}
