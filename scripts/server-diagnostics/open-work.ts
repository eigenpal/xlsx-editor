// The check of the open records of a collected supervisor trace
// (`openspec/changes/server-workbook-calculation/diagnostics.md`, "Account for each boundary",
// supervisor row; tasks 1.3 and 8.1). Test-side only.
//
// The supervisor sink writes one `workbook-open` record for each `workbook-opened` event, then one
// `open-work` record for each key of `OPEN_WORK_KEYS`, in that order, in one synchronous step. So
// the records of one open take the sequence numbers right after its `workbook-open`. The checks:
// - `open-work-incomplete`: an open whose work records are missing, dropped, out of order, of
//   another worker or repeated, or a work record outside the block of an open. A dropped record
//   keeps its sequence number, so a gap shows. Missing counts are never read as zero.
// - `open-work-mismatch`: a complete block whose counts break a relation that the open reply
//   decoder enforces (`workbook/protocol.ts`, `validWork`), or whose `temporaryBytes` is not the
//   framed input, the inflated entries and the largest XML decode buffer
//   (`supervisor/workbook-sessions.ts`: `OPEN_FRAME_BYTES` + `compressedBytes` +
//   `expandedBytes` + `peakXmlDecodeBytes`). The trace contradicts its owner. An open record
//   that another author wrote is a mismatch too: only the supervisor reports an open.
//
// The check reads codes and counts only. It never reads a payload.

import type { FindingCode } from './catalog.ts';
import { OPEN_FRAME_BYTES, OPEN_WORK_KEYS, type OpenWorkKey } from './codes.ts';
import type { DiagnosticEvent } from './recorder.ts';

/** Whether the counts of one complete open agree with each other and with the protocol. */
export function openWorkAgrees(w: Readonly<Record<OpenWorkKey, number>>): boolean {
  const temporary = OPEN_FRAME_BYTES + w.compressedBytes + w.expandedBytes + w.peakXmlDecodeBytes;
  return (
    Number.isSafeInteger(temporary) &&
    w.temporaryBytes === temporary &&
    // The relations of `validWork`: a workbook has a parsed part and elements, each typed cell
    // is one element, and decoding at most doubles the inflated bytes, two bytes per code unit.
    w.compressedBytes > 0 &&
    w.xmlParts > 0 &&
    w.xmlParts <= w.entries &&
    w.xmlParts <= w.parsedElements &&
    w.cells <= w.parsedElements &&
    w.parsedElements <= w.expandedBytes &&
    w.peakXmlDecodeBytes > 0 &&
    w.peakXmlDecodeBytes % 2 === 0 &&
    w.peakXmlDecodeBytes <= w.expandedBytes * 2
  );
}

/**
 * Checks the open blocks of `events`, in sequence order. Gives the count of opens whose block was
 * complete and agreed: the opens that the trace proves with their counts.
 */
export function checkOpens(
  events: readonly DiagnosticEvent[],
  find: (code: FindingCode, seq: number | null) => void
): number {
  let proven = 0;
  // The open whose block is being read, and the counts read so far.
  let open: DiagnosticEvent | null = null;
  let work: Record<OpenWorkKey, number> | null = null;
  let index = 0;
  const close = (complete: boolean): void => {
    if (open === null) return;
    if (!complete) find('open-work-incomplete', open.seq);
    else if (!openWorkAgrees(work!)) find('open-work-mismatch', open.seq);
    else proven += 1;
    open = null;
    work = null;
  };
  for (const e of events) {
    if ((e.kind === 'workbook-open' || e.kind === 'open-work') && e.author !== 'supervisor') {
      close(false);
      find('open-work-mismatch', e.seq);
      continue;
    }
    if (open !== null) {
      const expected = OPEN_WORK_KEYS[index]!;
      const inBlock =
        e.kind === 'open-work' &&
        e.seq === open.seq + 1 + index &&
        e.worker === open.worker &&
        e.code === expected &&
        e.value !== null;
      if (inBlock) {
        work![expected] = e.value!;
        index += 1;
        if (index === OPEN_WORK_KEYS.length) close(true);
        continue;
      }
      close(false);
    }
    if (e.kind === 'workbook-open') {
      open = e;
      work = Object.create(null) as Record<OpenWorkKey, number>;
      index = 0;
    } else if (e.kind === 'open-work') find('open-work-incomplete', e.seq);
  }
  close(false);
  return proven;
}
