// An instrumented test host for the two independent traces in edit.retry.
// The save scenarios keep their original host and inputs. This host uses the
// same clock, handlers, budgets, synthetic files and storage, and additionally
// records the stored frame after sync even if the worker never confirms it.
import {
  AREA_ALL,
  WRITER_CHUNK,
  WRITER_KEY,
  WRITER_LIMITS,
  input,
  FaultRegionStore,
  type WriterKey,
} from '../../packages/server/src/supervisor/__tests__/writer-host.ts';
import {
  COMMAND_PREFIX_BYTES,
  HEADER_BYTES,
  crc32,
  decodeHeader,
  readU64,
} from '../../packages/server/src/journal/frame';
import { layoutFor } from '../../packages/server/src/residency/region-store';
import { createManualClock, type ManualClock } from '../../packages/server/src/transport/clock';
import { writerHandlers } from '../../packages/server/src/workbook-writer/handlers';
import type { ViewPage, ViewQuery } from '../../packages/server/src/workbook/protocol';
import type { CapsuleHandlers } from '../../packages/server/src/supervisor/capsule';
import type { SupervisorLimitsInput } from '../../packages/server/src/supervisor/limits';
import {
  type SupervisorOptions,
  WorkbookSupervisor,
} from '../../packages/server/src/supervisor/supervisor';
import type { SupervisorEvent } from '../../packages/server/src/supervisor/telemetry';
import type { WriteRequest } from '../../packages/server/src/supervisor/writer-types';
import {
  FakeExecutor,
  recordingSink,
  type WorkerScript,
} from '../../packages/server/src/supervisor/__tests__/fakes';

const KiB = 1024;
export interface SyncedCommand {
  readonly kind: 'test-journal-synced';
  readonly sequence: number;
  readonly revision: number;
  readonly requestId: number;
}

/** A memory region store whose next sync can fail once (`failNextSync`). */
class ObservedStore extends FaultRegionStore {
  onCommand?: (command: SyncedCommand) => void;

  // Journal.#append writes each command as a single chunk. Initial images and restored region
  // copies start at zero. Never count the command bytes inside either as a new append.
  readonly #staged = new Map<number, SyncedCommand | null>();

  override async write(region: number, offset: number, data: Uint8Array): Promise<void> {
    await super.write(region, offset, data);
    const slot = this.layout.regions[region];
    if (!this.onCommand || slot?.kind !== 'active') return;
    if (offset === 0) {
      this.#staged.set(region, null);
      return;
    }
    if (this.#staged.has(region)) return;
    const start = slot.start + offset;
    const stored = this.bytes.subarray(start, start + data.byteLength);
    const header = decodeHeader(stored);
    if (header?.kind !== 'command') return;
    const payload = stored.subarray(HEADER_BYTES);
    if (
      payload.byteLength !== header.payloadBytes ||
      payload.byteLength < COMMAND_PREFIX_BYTES ||
      crc32(payload) !== header.payloadCrc
    )
      return;
    const requestId = readU64(
      new DataView(payload.buffer, payload.byteOffset, payload.byteLength),
      0
    );
    if (requestId > 0)
      this.#staged.set(region, {
        kind: 'test-journal-synced',
        sequence: header.sequence,
        revision: header.revision,
        requestId,
      });
  }

  override async sync(): Promise<void> {
    const staged = [...this.#staged.values()];
    this.#staged.clear();
    await super.sync();
    for (const frame of staged) if (frame) this.onCommand?.(frame);
  }
}

interface WriterHostOptions {
  readonly limits?: SupervisorLimitsInput;
  /** Worker scripts, in launch order. */
  readonly scripts?: readonly WorkerScript[];
  readonly handoff?: SupervisorOptions['handoff'];
  readonly onTrace?: SupervisorOptions['onEvent'];
  readonly onRes?: SupervisorOptions['onResidencyEvent'];
}

export type WriterHost = ReturnType<typeof observedWriter>;

/** One supervisor over the fake executor with the production writer handlers. */
export function observedWriter(options: WriterHostOptions = {}) {
  const limits = options.limits ?? WRITER_LIMITS;
  const clock: ManualClock = createManualClock(1_000);
  const handlers = (): CapsuleHandlers => {
    const w = writerHandlers({
      maxInputBytes: 64 * KiB,
      maxPageBytes: 4 * KiB,
      maxChunkBytes: WRITER_CHUNK,
    });

    return { open: w.open, view: w.view, write: w.write, confirm: w.confirm, save: w.save };
  };
  const exec = new FakeExecutor(clock, handlers, limits);
  exec.scripts.push(...(options.scripts ?? []));
  const store = new ObservedStore(layoutFor(exec.limits.residency));
  const events: SupervisorEvent[] = [];
  // The recorder refuses the incomplete marker if this bounded input tape fills up.
  const observations: (SupervisorEvent | SyncedCommand | { kind: 'test-observation-overflow' })[] =
    [];
  const observe = (item: SupervisorEvent | SyncedCommand) => {
    if (observations.length < 4095) observations.push(item);
    else if (observations.length === 4095) observations.push({ kind: 'test-observation-overflow' });
  };
  store.onCommand = observe;
  const created = WorkbookSupervisor.create({
    executor: exec,
    store,
    clock,
    limits,
    sessionFormat: 'editable',
    handoff: options.handoff ?? (async () => ({ kind: 'handed-off' })),
    onEvent: (event) => {
      observe(event);
      events.push(event);
      options.onTrace?.(event);
    },
    onResidencyEvent: (e) => options.onRes?.(e),
  });
  if (!created.ok) throw new Error(`supervisor: ${created.reason}`);
  const supervisor = created.value;

  /** Moves the clock in 50 ms steps and delivers every queued link byte after each step. */
  async function advance(ms: number): Promise<void> {
    for (let left = ms; left > 0; left -= 50) {
      clock.advance(Math.min(50, left));
      await exec.flush();
    }
  }
  /** Waits for `promise` while the clock moves, at most 5 s of test time. */
  async function settle<T>(promise: Promise<T>): Promise<T> {
    let done = false;
    void promise.then(
      () => (done = true),
      () => (done = true)
    );
    for (let i = 0; i < 100 && !done; i++) await advance(50);
    return promise;
  }
  let request = 0;
  /** The next transport request number of this host (views and writes share it). */
  const nextRequest = () => ++request;

  return {
    clock,
    exec,
    store,
    supervisor,
    events,
    observations,

    advance,
    settle,
    nextRequest,
    /** Opens a session: with `bytes` a new one, without them a restore or a recovery. */
    open(bytes?: Uint8Array, key: WriterKey = WRITER_KEY) {
      return settle(
        supervisor.open(bytes === undefined ? { ...key } : { ...key, input: input(bytes) })
      );
    },
    /** Reads the first page of the whole sheet `sheet` at `revision`. */
    async view(revision: number, key: WriterKey = WRITER_KEY, maxCells = 64) {
      const out = recordingSink();
      const pages: ViewPage[] = [];
      const query: ViewQuery = {
        revision,
        generation: 0,
        sheet: 0,
        area: AREA_ALL,
        maxCells,
        after: null,
      };
      const sent = supervisor.submit({
        kind: 'view',
        ...key,
        request: nextRequest(),
        revision,
        query,
        sink: { ...out.sink, view: (page) => pages.push(page) },
      });
      for (let i = 0; i < 40 && out.ended.length === 0; i++) await advance(50);
      return { sent, ended: out.ended[0], page: pages[0] };
    },
    /** Sends one write through `supervisor.write`, with a new transport request number. */
    write(bytes: Uint8Array, generation: string, extra: Partial<WriteRequest> = {}) {
      return settle(
        supervisor.write({
          ...WRITER_KEY,
          request: nextRequest(),
          generation,
          bytes,
          signal: new AbortController().signal,
          checkExecution: () => true,
          checkCommit: () => true,
          ...extra,
        })
      );
    },
  };
}
