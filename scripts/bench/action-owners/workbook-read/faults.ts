// Fault controls of the workbook read owner. Each control runs one fixed check against a
// harness-only fault: a stored result that the file changed, a proof layer with a wrong value,
// text with its markup child removed, an independent count route that sees one element more, a
// supervisor view that drops every cancel, gives every open a signal that never fires, takes the
// host gate off every open or view command or answers every release check with "not released",
// a backend that answers every owner release call with "remembers",
// or an upload signal that never fires. The check must observe another outcome than it expects.
// A control that the check does not detect is an error of the run: the check could then pass for
// a broken reader.
import { buildXlsx } from '../../../fixtures/builder.ts';
import { itemsWorkbook } from '../../../fixtures/items-catalog.ts';
import { loadedIdentity } from './harness.ts';
import { ownerForgot } from './owner-checks.ts';
import { READ_CASES, readChecks } from './read-checks.ts';
import { REAL_STEPS, type ViewSteps } from './read-session.ts';
import { routeCounts } from './package-route.ts';
import {
  markupBook,
  markupText,
  openCounts,
  pageItems,
  provenProof,
  sourceItems,
  SOURCE_CASES,
} from './source-checks.ts';
import { UPLOAD_CASES, uploadChecks, type SignalOf } from './upload-checks.ts';

/** The harness identity of this family, taken when the module loads. */
export const FAULTS_IDENTITY = loadedIdentity('faults');

export interface FaultResult {
  readonly control: string;
  readonly detected: boolean;
}

/** The item workbook with the stored result of D4 changed from 31 to 32. */
function changedResult(): Uint8Array {
  const book = itemsWorkbook();
  const sheet = book.sheets[0]!;
  const rows = sheet.rows.replace('<v>31</v>', '<v>32</v>');
  if (rows === sheet.rows) throw new Error('fault fixture');
  return buildXlsx({ ...book, sheets: [{ ...sheet, rows }] });
}

/** A supervisor view that drops every cancel. */
const dropsCancel: ViewSteps = { ...REAL_STEPS, cancel: () => false };

/** An upload signal that never fires: an `AbortSignal` of a controller that the check never aborts. */
const deafSignal: SignalOf = () => new AbortController().signal;

/** A supervisor view that gives every open a signal that never fires. */
const deafOpen: ViewSteps = { ...REAL_STEPS, signal: () => new AbortController().signal };

/** A supervisor view whose release check always answers "not released". */
const dropsRelease: ViewSteps = { ...REAL_STEPS, released: () => false };

/** A supervisor view that takes the host gate off every open, or off every view command. */
const dropsOpenGate: ViewSteps = { ...REAL_STEPS, openGate: () => undefined };
const dropsViewGate: ViewSteps = { ...REAL_STEPS, viewGate: () => undefined };

/** An independent route that sees one element more than the package holds. */
const extraElement = (bytes: Uint8Array) => {
  const route = routeCounts(bytes);
  return route === null ? null : { ...route, parsedElements: route.parsedElements + 1 };
};

const expectedOf = (check: string) => {
  const k = SOURCE_CASES.find((c) => c.check === check);
  if (!k) throw new Error('fault control names no check');
  return k.expected;
};

export async function faultControls(): Promise<FaultResult[]> {
  const bytes = changedResult();
  const out: FaultResult[] = [
    {
      control: 'page-changed-result',
      detected: pageItems(bytes) !== expectedOf('workbook-read.source.page.items'),
    },
    {
      control: 'cell-source-changed-result',
      detected: sourceItems(bytes) !== expectedOf('workbook-read.source.cell-source.items'),
    },
    {
      // A proven source ignores the stored result by design, so its fault is a wrong proof.
      control: 'proof-wrong-value',
      detected: provenProof(undefined, 32) !== expectedOf('workbook-read.source.proven.proof'),
    },
  ];
  out.push({
    control: 'markup-removed',
    detected:
      markupText(markupBook('')) !== expectedOf('workbook-read.source.cell-source.markup-text'),
  });
  out.push({
    control: 'route-extra-element',
    detected:
      openCounts(undefined, extraElement) !== expectedOf('workbook-read.source.open.counts'),
  });
  const read = async (steps: ViewSteps, check: string) => {
    const r = await readChecks(
      steps,
      READ_CASES.filter((k) => k.check === check).map((k) => ({ ...k, ids: k.ids.slice(0, 1) }))
    );
    return r.length === 1 && r[0]!.actual !== r[0]!.expected;
  };
  out.push({
    control: 'view-drops-cancel',
    detected: await read(dropsCancel, 'workbook-read.submit-view.active.close-in-flight'),
  });
  out.push({
    control: 'open-signal-deaf',
    detected: await read(deafOpen, 'workbook-read.activate.active.close-restoring'),
  });
  out.push({
    control: 'open-gate-dropped',
    detected: await read(dropsOpenGate, 'workbook-read.host-gate.active.open-revoked'),
  });
  out.push({
    control: 'view-gate-dropped',
    detected: await read(dropsViewGate, 'workbook-read.host-gate.active.view-revoked'),
  });
  out.push({
    control: 'owner-answer-dropped',
    detected:
      (await ownerForgot(() => false)) !==
      READ_CASES.find((k) => k.check === 'workbook-read.owner-release.active.forgot')?.expected,
  });
  out.push({
    control: 'release-check-dropped',
    detected: await read(dropsRelease, 'workbook-read.release.active.released-close'),
  });
  const upload = async (check: string) => {
    const r = await uploadChecks(
      deafSignal,
      UPLOAD_CASES.filter((k) => k.check === check).map((k) => ({ ...k, ids: k.ids.slice(0, 1) }))
    );
    return r.length === 1 && r[0]!.actual !== r[0]!.expected;
  };
  out.push({
    control: 'upload-signal-deaf',
    detected: await upload('workbook-read.upload-guard.active.abort-pending'),
  });
  out.push({
    control: 'setup-signal-deaf',
    detected: await upload('workbook-read.upload-setup.active.bound'),
  });
  return out;
}
