// The checks of the worker opens of one workbook study case (server-workbook-calculation task
// 2.2; diagnostics.md, the open row). Development-only. Each activation must have its planned
// mode, the exact work of the committed input (`FIXTURE_OPEN_WORK`), every boundary reading, and
// readings that fit the worker limits and the outside samples of the same worker. A reading that
// is missing refuses the case: a failure to read a counter is never a pass. The one exception is
// the sampled peak of an open too short to be sure of a watchdog sample (below). A gap field names
// an activation index and a fixed key, never a value.
import { SAMPLE_INTERVAL_MS } from '../../packages/server/src/isolation/watchdog';
import { ACTIVATION_PLAN, FIXTURE_OPEN_WORK, OPEN_WORK_KEYS, type WorkbookCaseId } from './cases';
import { type Activation, OPEN_READING_KEYS } from './activations';
import type { GapSink, WorkbookCaseRecord } from './evidence';
import { WORKBOOK_PROFILE } from './profile';

/** The bytes of one page of a worker group, for the page fault bound. */
const PAGE_BYTES = 4096;
/** Each outside timestamp rounds down to microseconds. The difference loses less than one. */
const CLOCK_ROUNDING_MICROS = 1;

/**
 * Whether the sampled peak of an open can be absent with no failed reading. The sampled peak is
 * the largest `memory.current` of the watchdog samples taken while the operation ran, and the
 * watchdog takes its next sample one interval after the previous one completes, on a schedule of
 * the worker, not of the operation. So an open shorter than one interval can fall between two
 * samples. Require an explicit zero count. A failed reading gives null. The elapsed time must be present
 * and below one interval. Both exact boundary peaks are still required. Any
 * longer open must show its sampled peak; an absent one there is an unread reading. Nothing
 * stands in for the absent peak: it stays missing, and no check uses it.
 */
function peakMayBeUnsampled(open: Activation['open']): boolean {
  const elapsed = open.elapsedMs;
  return (
    open.peakMemoryBytes === null &&
    open.memorySampleCount === 0 &&
    elapsed !== null &&
    elapsed < SAMPLE_INTERVAL_MS &&
    open.memoryPeakAtBeginBytes !== null &&
    open.memoryPeakAtEndBytes !== null
  );
}

/** Check the activations of one record against the plan of its case. */
export function activationGaps(id: WorkbookCaseId, r: WorkbookCaseRecord, gap: GapSink): void {
  const plan = ACTIVATION_PLAN[id];
  const w = WORKBOOK_PROFILE.worker;
  const limits = WORKBOOK_PROFILE.supervisor.supervisor;
  if (r.activationFaults !== 0) gap('activation-unpaired');
  if (
    r.activations.length !== plan.length ||
    r.activations.some((a, i) => a.mode !== plan[i]!.mode)
  )
    gap('activation-modes');
  r.activations.forEach((a, i) => {
    const want = plan[i];
    for (const k of OPEN_WORK_KEYS)
      if (a.work[k] !== FIXTURE_OPEN_WORK[k]) gap('open-work-mismatch', `${i}:${k}`);
    const unsampled = peakMayBeUnsampled(a.open);
    const missing = OPEN_READING_KEYS.filter(
      (k) => a.open[k] === null && !(unsampled && k === 'peakMemoryBytes')
    );
    for (const k of missing) gap('open-unread', `${i}:${k}`);
    if (want !== undefined && a.views !== want.views) gap('views-mismatch', String(i));
    if (missing.length > 0) return;
    const o = a.open as Readonly<Record<(typeof OPEN_READING_KEYS)[number], number>>;
    const bad = (what: string) => gap('open-inconsistent', `${i}:${what}`);
    // `memory.peak` of one group never goes down: begin, end, then the next outside sample.
    if (o.memoryPeakAtBeginBytes <= 0 || o.memoryPeakAtEndBytes < o.memoryPeakAtBeginBytes)
      bad('memoryPeakAtEndBytes');
    if (o.memoryPeakAtEndBytes > w.memoryMaxBytes) bad('memoryMaxBytes');
    // The sampled peak of the operation is a positive reading of the same group within the same
    // window: a live worker always holds memory.
    // No case cancels an open. The first periodic tick can start just after the open begins.
    // Later ticks wait a full interval after completion. Allow one millisecond of timer granularity.
    const mostTicks = 1 + Math.floor(o.elapsedMs / (SAMPLE_INTERVAL_MS - 1));
    if ((!unsampled && o.memorySampleCount === 0) || o.memorySampleCount > mostTicks)
      bad('memorySampleCount');
    if (!unsampled && (o.peakMemoryBytes <= 0 || o.peakMemoryBytes > o.memoryPeakAtEndBytes))
      bad('peakMemoryBytes');
    // The matching sample is the first outside reading of this worker after its open; the open
    // ran after the preceding reading (or the case start), possibly after an idle gap.
    const sample = want === undefined ? undefined : r.samples[want.sample];
    const before =
      want === undefined || want.sample === 0 ? 0 : r.samples[want.sample - 1]?.tMicros;
    if (
      sample === undefined ||
      sample.memoryPeakBytes === null ||
      sample.memoryPeakBytes < o.memoryPeakAtEndBytes
    )
      bad('sample');
    // Swap is off, so a group can hold at most memory.max of pages at once; a small open never
    // faults more pages than that. Major faults are a subset of all faults. Zero is genuine.
    if (o.majorPageFaults > o.pageFaults || o.pageFaults > w.memoryMaxBytes / PAGE_BYTES)
      bad('pageFaults');
    // The open fits between the two outside timestamps and within the case deadline.
    if (
      o.elapsedMs >= limits.maintenanceElapsedMs ||
      o.elapsedMs > WORKBOOK_PROFILE.caseDeadlineMs ||
      sample === undefined ||
      before === undefined ||
      o.elapsedMs * 1000 > sample.tMicros - before + CLOCK_ROUNDING_MICROS
    )
      bad('elapsedMs');
    // The group CPU of the matching sample is cumulative for this worker since its launch, so it
    // holds the CPU of the open. Also at most `pidsMax` tasks on one CPU each, plus one period.
    if (
      o.cpuMicros >= limits.maintenanceCpuMicros ||
      o.cpuMicros > o.elapsedMs * 1000 * w.pidsMax + w.cpuPeriodMicros ||
      sample === undefined ||
      sample.cpuUsageMicros === null ||
      o.cpuMicros > sample.cpuUsageMicros
    )
      bad('cpuMicros');
  });
}
