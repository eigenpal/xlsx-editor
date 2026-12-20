// The planned worker loss of the `recover` case of the workbook study (server-workbook-calculation
// task 2.2; design section 6 for the resident worker and its cleanup). Development-only. ECMA-376
// is silent on server processes.
//
// The study gives the production supervisor a narrow forwarding executor. Each member calls the
// real executor and adds no behavior, except that the gate remembers the resident worker of the
// last successful `startResident`. The `recover` case may then lose that worker once: only the
// first worker of the case, only while it is idle, and only through the regular worker close
// (`ResidentWorker.close`). The supervisor stays open and sees an ended worker, as after any loss.
// No signal is sent, and no other case can close a worker.
import type { ProductionSupervisorOptions } from '../../packages/server/src/supervisor/linux-port';
import type { WorkbookCaseId } from './cases';

/** The executor members that the production supervisor uses. */
export type ResidentExecutor = ProductionSupervisorOptions['executor'];

/** The fixed codes of a refused loss. A refusal throws `Error(code)` and closes nothing. */
export type LossRefusal = 'loss-case' | 'loss-twice' | 'loss-none' | 'loss-replaced' | 'loss-busy';

export interface LossGate {
  /** The forwarding executor for `createProductionSupervisor`. */
  readonly executor: ResidentExecutor;
  /** Close the current idle worker through its regular close, once, in `recover` only. */
  loseWorker(): Promise<void>;
}

export function createLossGate(executor: ResidentExecutor, caseId: WorkbookCaseId): LossGate {
  type Worker = Extract<ReturnType<ResidentExecutor['startResident']>, { ok: true }>['value'];
  let current: Worker | null = null;
  let started = 0;
  let used = false;
  const forward: ResidentExecutor = Object.freeze({
    get ready() {
      return executor.ready;
    },
    startResident(request: { readonly mode: number }) {
      const made = executor.startResident(request);
      if (made.ok) {
        current = made.value;
        started++;
      }
      return made;
    },
    forgetJob: (job: number) => executor.forgetJob(job),
    reap: () => executor.reap(),
  });
  return {
    executor: forward,
    async loseWorker() {
      const refuse = (code: LossRefusal): never => {
        throw new Error(code);
      };
      if (caseId !== 'recover') refuse('loss-case');
      if (used) refuse('loss-twice');
      const worker = current as Worker | null;
      if (worker === null) return refuse('loss-none');
      if (started !== 1) refuse('loss-replaced');
      if (worker.state !== 'idle') refuse('loss-busy');
      used = true;
      await worker.close();
    },
  };
}
