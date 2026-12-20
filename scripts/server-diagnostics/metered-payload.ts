// The same trusted synthetic cases run in memory and through the isolated gate.
// The gate owns the ordinal, attempt and clock. No application body enters the meter.
import type {
  OperationRequest,
  PayloadControl,
  PayloadModule,
} from '../../packages/server/src/isolation/gate';
import { OPERATION_OK } from '../../packages/server/src/supervisor/capsule';
import { run as echo } from '../../packages/server/src/supervisor/payload-echo';
import { syntheticPayload } from '../server-isolation/payload-synthetic';
import { METER_KINDS, type WorkerMeter } from './worker-meter';

type Write = (op: OperationRequest, kind: 1 | 2 | 3 | 4 | 5 | 6, value: number) => void;
type Payload = 'echo' | 'synthetic';

/** The expected work uses the case specification independently of the payload loop. */
export const expectedWork = (revision: number): number => (revision % 10 === 1 ? 100_000 : 0);

function measured(control: PayloadControl, payload: Payload, write: Write): Promise<number> {
  let active: OperationRequest | undefined;
  const run =
    payload === 'echo'
      ? echo
      : syntheticPayload((units) => {
          if (active) write(active, METER_KINDS.work, units);
        });
  return run({
    ...control,
    operations: (handler) =>
      control.operations(async (op) => {
        active = op;
        write(op, METER_KINDS.start, 0);
        try {
          const code = await handler(op);
          write(op, code === OPERATION_OK ? METER_KINDS.complete : METER_KINDS.refused, 0);
          return code;
        } catch (error) {
          const cancelled = error instanceof Error && error.message === 'cancelled';
          write(op, cancelled ? METER_KINDS.cancel : METER_KINDS.fail, 0);
          throw error;
        } finally {
          active = undefined;
        }
      }),
  });
}

/** Test the operation loop in memory with the same events as the live gate. */
export function meteredRun(
  meter: WorkerMeter,
  payload: Payload = 'synthetic'
): PayloadModule['run'] {
  return (control) =>
    measured(control, payload, (op, kind, value) => {
      meter.record(kind, op.job, op.attempt, value);
    });
}

/** Only selected in a diagnostic build. A missing meter leaves the evidence incomplete. */
export function measuredEntry(payload: Payload): PayloadModule['run'] {
  return (control) =>
    measured(control, payload, (_op, kind, value) => {
      control.meter?.(kind, value);
    });
}
