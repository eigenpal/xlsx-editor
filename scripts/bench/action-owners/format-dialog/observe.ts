// The observation of one case, from plain inputs: the saved bytes and the page state before the
// dialog opened and at the end, the listener work since before the dialog opened, and the dialog
// and opener at the end. `run.ts` reads these in the browser; the tests feed changed bytes and
// states, so each wrong result has a permanent negative example. It reads the bytes with the
// independent reader (`read.ts`) only.

import {
  classify,
  inputOf,
  TARGET,
  XF_NUMBER,
  type DialogCase,
  type Observation,
} from './cases.ts';
import { formatOf, readStyles, type StyleRead } from './read.ts';

/** What the page gave for one case. */
export interface PageFacts {
  /** The saved bytes before the dialog opened, and at the end. */
  readonly before: Uint8Array;
  readonly after: Uint8Array;
  readonly revisionBefore: number;
  readonly revisionAfter: number;
  /** The listener work since before the dialog opened. */
  readonly changeEvents: number;
  readonly rejectionEvents: number;
  readonly dispatched: boolean;
  readonly dialogOpen: boolean;
  /** Null when the dialog is still open, so the opener was not read. */
  readonly openerEnabled: boolean | null;
  readonly refusal: string | null;
}

/** A failure to observe, with a fixed code. */
export class ObserveFailure extends Error {
  constructor(readonly code: string) {
    super(code);
  }
}

function read(bytes: Uint8Array): StyleRead {
  const r = readStyles(bytes);
  if (!r.ok) throw new ObserveFailure('package-unreadable');
  return r.facts;
}

const sameBytes = (a: Uint8Array, b: Uint8Array) =>
  a.byteLength === b.byteLength && a.every((x, i) => x === b[i]);

/**
 * Whether two reads hold the same cells with the same content, and, for each cell but `except`,
 * the same whole cell format and code.
 */
function compare(a: StyleRead, b: StyleRead, except: string) {
  const refs = [...new Set([...a.cells.keys(), ...b.cells.keys()])];
  const contentSame = refs.every((r) => a.cells.get(r)?.content === b.cells.get(r)?.content);
  // The dialog also lists codes that no cell uses. Applying a format must preserve them.
  const othersFormatSame =
    [...a.numFmts].every(([id, code]) => b.numFmts.get(id) === code) &&
    a.xfs.every((xf, i) => xf.numFmtId === b.xfs[i]?.numFmtId && xf.rest === b.xfs[i]?.rest) &&
    refs
      .filter((r) => r !== except)
      .every((r) => JSON.stringify(formatOf(a, r)) === JSON.stringify(formatOf(b, r)));
  return { contentSame, othersFormatSame };
}

/**
 * The observation of `k` from `facts`. `input` is the generated workbook: the bytes before the
 * dialog opened must hold its cells, contents and formats, so the baseline is the case's input.
 */
export function observe(k: DialogCase, input: Uint8Array, facts: PageFacts): Observation {
  const generated = read(input);
  const pre = read(facts.before);
  const post = read(facts.after);
  const start = compare(generated, pre, '');
  if (!start.contentSame || !start.othersFormatSame) throw new ObserveFailure('baseline-differs');
  const target = formatOf(post, TARGET);
  if (!target) throw new ObserveFailure('no-target');
  const { contentSame, othersFormatSame } = compare(pre, post, TARGET);
  const revisionDelta = facts.revisionAfter - facts.revisionBefore;
  const bytesSame = sameBytes(facts.before, facts.after);
  return {
    code: classify({
      dispatched: facts.dispatched,
      revisionDelta,
      changeEvents: facts.changeEvents,
      dialogOpen: facts.dialogOpen,
      openerEnabled: facts.openerEnabled,
      bytesSame,
      contentSame,
      othersFormatSame,
      targetIsCaseCode: target.code === inputOf(k).code,
      targetXfApplies: target.rest === XF_NUMBER,
    }),
    dispatched: facts.dispatched,
    revisionDelta,
    changeEvents: facts.changeEvents,
    rejectionEvents: facts.rejectionEvents,
    dialogOpen: facts.dialogOpen,
    openerEnabled: facts.openerEnabled,
    targetNumFmtId: target.id,
    targetCode: target.code,
    targetXf: target.rest,
    numFmtDelta: post.numFmts.size - pre.numFmts.size,
    cellXfDelta: post.xfs.length - pre.xfs.length,
    contentSame,
    othersFormatSame,
    bytesSame,
    refusal: facts.refusal,
  };
}
