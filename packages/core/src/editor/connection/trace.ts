// A bounded record of the client side of a connected edit (server task 8.4): each input, send,
// retry, receipt, refusal, late reply, page and publication, by run-local ordinals only. It holds
// no workbook value, name, address, generation or digest, so a record can leave the trusted test
// harness. When it is full it keeps counting what it dropped, and reports incomplete evidence.

/** The kinds of client records, a fixed catalog. */
export type TraceEvent =
  | 'input'
  | 'send'
  | 'retry'
  | 'receipt'
  | 'duplicate'
  | 'recovered'
  | 'refused'
  | 'late'
  | 'view'
  | 'page'
  | 'publish'
  | 'gap'
  | 'calculation'
  | 'offline'
  | 'online'
  | 'discard'
  | 'fault'
  | 'dispose';

export interface TraceRecord {
  /** The order of the record in this controller. */
  readonly seq: number;
  readonly event: TraceEvent;
  /** The local input that the record serves, when it serves one. */
  readonly input?: number;
  readonly request?: number;
  readonly revision?: number;
  readonly run?: number;
  readonly view?: number;
  readonly attempt?: number;
}

/** The most records that one controller keeps. */
export const MAX_TRACE_RECORDS = 512;

export interface TraceReport {
  readonly records: readonly TraceRecord[];
  readonly dropped: number;
  /** True when a record was dropped: the evidence cannot certify a complete path. */
  readonly incomplete: boolean;
}

export class ConnectionTrace {
  #records: TraceRecord[] = [];
  #seq = 0;
  #dropped = 0;

  constructor(private readonly limit = MAX_TRACE_RECORDS) {}

  note(event: TraceEvent, fields: Omit<TraceRecord, 'seq' | 'event'> = {}): void {
    this.#seq += 1;
    if (this.#records.length >= this.limit) {
      this.#dropped += 1;
      return;
    }
    this.#records.push(Object.freeze({ seq: this.#seq, event, ...fields }));
  }

  report(): TraceReport {
    return { records: [...this.#records], dropped: this.#dropped, incomplete: this.#dropped > 0 };
  }
}
