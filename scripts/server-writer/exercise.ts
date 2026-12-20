// The isolated writer cases (server-workbook-calculation tasks 2.3 and 2.4). Development-only. Only
// the worker opens the package and applies commands. The supervisor side reads fixed fixture
// bytes, sends fixed raw commands through the production grant boundary of editable sessions
// (`attachWorkbookEdits`), and compares every answer, receipt and page with independent
// constants. The cell values are those of `x:c` (`CT_Cell`, ECMA-376 Part 1, 18.3.1.4), with the
// formula `x:f` (`CT_CellFormula`, 18.3.1.40) and its stored value `x:v` (`s:ST_Xstring`,
// 18.3.1.96). The input has manual calculation (`x:calcPr`, `CT_CalcPr`, 18.2.2; its `calcMode`
// is `ST_CalcMode` `manual`), and no case asks for an evaluation, so an edit keeps the stored
// values of the dependent formulas and marks them stale.
//
// Each committed receipt carries the SHA-256 of the canonical command, not of the raw input: the
// request id and the session generation are left out, so a retry has the same digest. The
// expected digests below come from the canonical text of each command, written out here, so a
// receipt with any other digest fails its step.
//
// The save cases (task 2.4) save through the same facade and read each copy to its end
// (`save-exercise.ts`). A reopen closes the first session, registers a new document, and opens
// the delivered copy through the same facade on a new worker; its page must show the values that
// the copy rules give. The supervisor side never opens a copy.
import { createHash } from 'node:crypto';
import { createHostAuthority } from '../../packages/server/src/authority/authority';
import type { DocumentOperation } from '../../packages/server/src/authority/types';
import type { WriterAnswer } from '../../packages/server/src/supervisor/writer-types';
import type { AccessResult, DeliveredWrite } from '../../packages/server/src/workbook-access/types';
import { attachWorkbookEdits } from '../../packages/server/src/workbook-access/supervised-edits';
import type { OpenSummary, ViewPage } from '../../packages/server/src/workbook/protocol';
import { readRegularFile } from '../server-isolation/bounded-read';
import { type OutcomeCode, PAGE_CELLS, SAVE_CASES, SAVE_MAX_OUTPUT_BYTES } from './cases';
import type { WriterExercise, WriterStep } from './exercise-types';
import {
  CALCULATION_OFFERS,
  type DeliveredCopy,
  SAVE_OPS,
  isSaveRefusal,
  keptCopy,
  readCopy,
  unchangedCopy,
} from './save-exercise';

/** `fixtures/items/items-manual.xlsx`: sheet `Items`, B2 = 2, D2 = B2*C2, D4 = SUM(D2:D3). */
export const INPUT_PATH = 'fixtures/items/items-manual.xlsx';
const INPUT_SHA256 = '34e9cf8b6d2172489b3b0d1a10e08b087bead8cabcfeb2bd4e875b34e946b8d3';

/** The 13 cells of the input, in page order: row, column, stored value, formula. */
const CELLS = [
  [0, 0, 'Item', false],
  [0, 1, 'Quantity', false],
  [0, 2, 'Price', false],
  [0, 3, 'Total', false],
  [1, 0, 'A', false],
  [1, 1, 2, false],
  [1, 2, 5, false],
  [1, 3, 10, true],
  [2, 0, 'B', false],
  [2, 1, 3, false],
  [2, 2, 7, false],
  [2, 3, 21, true],
  [3, 3, 31, true],
] as const;

/** The workbook state that a page must show: the value of B2, and whether formulas are stale. */
interface PageState {
  readonly b2: number;
  readonly stale: boolean;
}

/** The change that a one-cell edit reports: a worksheet part and the shared change list. */
const EDIT_CHANGE = Object.freeze({
  parts: 2,
  cells: 1,
  rows: 0,
  effects: 1,
  wholeWorkbook: false,
  history: 'added',
  stepRefused: null,
});
/** The change that an undo or a redo of that edit reports: the history moved one step. */
const STEP_CHANGE = Object.freeze({
  parts: 1,
  cells: 0,
  rows: 1,
  effects: 0,
  wholeWorkbook: false,
  history: 'moved',
  stepRefused: null,
});

/**
 * The canonical text of each command that a case commits, in the key order of the canonical
 * command (`packages/server/src/workbook-command/encode.ts`): protocol, kind, base revision, and
 * for an edit its operations and both selections. Every case edits B2 to 4 on revision 1; the
 * history case undoes it on revision 2 and redoes it on revision 3.
 */
export const COMMITTED_COMMANDS = Object.freeze({
  edit: '{"protocol":1,"kind":"edit","baseRevision":1,"ops":[{"op":"setCellValue","sheet":"Items","ref":"B2","value":{"type":"number","value":4}}],"selectionBefore":null,"selectionAfter":null}',
  undo: '{"protocol":1,"kind":"undo","baseRevision":2}',
  redo: '{"protocol":1,"kind":"redo","baseRevision":3}',
});
/** SHA-256 of each text of `COMMITTED_COMMANDS`, in lowercase hex. A test computes them again. */
export const COMMITTED_DIGESTS = Object.freeze({
  edit: '2d0018c813be2b6d1803a52cda22e7211145823d3fb221e6cb99d29f29a8dee6',
  undo: '0d56d61787b191119ab0de3925340fc5506f05ef0a96e59c0d1b63ea943214a3',
  redo: '26a238cdc3d8194df872df1f493884da41af67894146deed3388a5519f07ba29',
});
const HEX32 = /^[0-9a-f]{32}$/;
const EDIT_OPS = ['workbook.edit', 'workbook.read'] as const satisfies readonly DocumentOperation[];
const encoder = new TextEncoder();

type Write = AccessResult<DeliveredWrite<WriterAnswer, OpenSummary>>;
type Receipt = Extract<WriterAnswer, { kind: 'committed' }>['receipt'];

const sameReceipt = (a: Receipt, b: Receipt) =>
  a.requestId === b.requestId &&
  a.kind === b.kind &&
  a.baseRevision === b.baseRevision &&
  a.revision === b.revision &&
  a.outcome === b.outcome &&
  a.contentDigest === b.contentDigest;

/** The summary of a session that holds `revision`, never evaluated. */
function summaryAt(s: OpenSummary, revision: number, stale: boolean): boolean {
  return (
    s.revision === revision &&
    s.generation === 0 &&
    s.sheets === 1 &&
    s.formulaCells === null &&
    s.evaluations === 0 &&
    s.workbookStale === stale &&
    s.staleSheets === (stale ? 1 : 0)
  );
}

export const exercise: WriterExercise = async (rig) => {
  const { caseId: id } = rig;
  const steps: WriterStep[] = [];
  const counts: Record<string, number> = {};
  let cells = 0;
  let staleCells = 0;
  let evaluations = 0;
  let committed = 0;
  let duplicates = 0;
  let answersRefused = 0;
  let copyBytes = 0;
  let reopenBytes = 0;
  let opens = 1;
  const finish = (step: string, outcome: OutcomeCode) => {
    const code: OutcomeCode = rig.signal.aborted ? 'aborted' : outcome;
    steps.push({ step, outcome: code });
    if (code !== 'ok') throw new Error('step');
  };
  /** The first failed check of a step, or `ok`. */
  const first = (...checks: readonly (readonly [boolean, OutcomeCode])[]): OutcomeCode =>
    checks.find(([passed]) => !passed)?.[1] ?? 'ok';
  const host = createHostAuthority({
    clock: { now: () => 1_000_000 + Math.floor(rig.now() / 1000) },
  });
  const supervisor = rig.compose({ handoff: async () => ({ kind: 'handed-off' }) });
  const access = attachWorkbookEdits(host, supervisor);
  const stop = () => {
    void access.dispose();
  };
  rig.signal.addEventListener('abort', stop, { once: true });
  let pass = false;
  try {
    const bytes = readRegularFile(INPUT_PATH, 4096);
    const tenant = 'tenant-a';
    const principal = 'editor';
    const registered = host.registerDocument(tenant);
    if (
      !bytes.ok ||
      !registered.ok ||
      createHash('sha256').update(bytes.bytes).digest('hex') !== INPUT_SHA256
    )
      throw new Error('input');
    const document = registered.value;
    const grant = (owner: string, operations: readonly DocumentOperation[], on = document) => {
      const result = host.issueGrant({
        tenant,
        principal: owner,
        scope: { document: on, operations: [...operations] },
        expiresAt: 1_300_000,
      });
      if (!result.ok) throw new Error('grant');
      return result.value.token;
    };
    const token = grant(principal, SAVE_CASES.includes(id) ? SAVE_OPS : EDIT_OPS);
    const upload = bytes.bytes;
    /** The upload of a package in two chunks, as a host sends it. */
    const chunked = (b: Uint8Array) => ({
      declaredBytes: b.byteLength,
      chunks: (async function* () {
        yield b.subarray(0, 7);
        yield b.subarray(7);
      })(),
    });
    finish(
      'open',
      first(
        [rig.launches() === 0, 'launch-mismatch'],
        [access.counters().sessionsOpen === 0, 'counter-mismatch']
      )
    );
    const session = await access.open({
      tenant,
      principal,
      document,
      token,
      upload: chunked(upload),
    });
    if (!session.ok) {
      finish('load', 'access-refused');
      throw new Error('load');
    }
    const { handle, summary } = session.value;
    /** The session that the last steps read and the close ends: the reopened one after a reopen. */
    let closing = handle;
    const generation = handle.generation;
    const loaded = await rig.sample('load');
    evaluations = Math.max(evaluations, summary.evaluations);
    finish(
      'load',
      first(
        [rig.launches() === 1, 'launch-mismatch'],
        [loaded.workerGroups === 1, 'sample-mismatch'],
        [
          session.value.revision === 1 && summaryAt(summary, 1, false) && HEX32.test(generation),
          'answer-mismatch',
        ]
      )
    );

    // The raw commands of the client, as the command decoder takes them.
    const command = (fields: Record<string, unknown>) =>
      encoder.encode(JSON.stringify({ protocol: 1, generation, ...fields }));
    const setB2 = (requestId: number, baseRevision: number, value: number) =>
      command({
        requestId,
        baseRevision,
        kind: 'edit',
        ops: [{ op: 'setCellValue', sheet: 'Items', ref: 'B2', value: { type: 'number', value } }],
      });
    const write = async (input: Uint8Array, as = token): Promise<Write> => {
      const result = await access.write(handle, as, input);
      if (result.ok) evaluations = Math.max(evaluations, result.value.summary.evaluations);
      return result;
    };
    /** A committed answer of `kind` from `base`, with its exact change. */
    const isCommitted = (
      r: Write,
      requestId: number,
      kind: 'edit' | 'undo' | 'redo',
      base: number,
      stale: boolean
    ): OutcomeCode => {
      if (!r.ok) return 'access-refused';
      const { answer, revision, summary: s } = r.value;
      if (answer.kind !== 'committed') return 'answer-mismatch';
      const want = kind === 'edit' ? EDIT_CHANGE : STEP_CHANGE;
      const c = answer.change;
      const receipt = answer.receipt;
      const ok =
        revision === base + 1 &&
        summaryAt(s, base + 1, stale) &&
        receipt.requestId === requestId &&
        receipt.kind === kind &&
        receipt.baseRevision === base &&
        receipt.revision === base + 1 &&
        receipt.outcome === 'accepted' &&
        receipt.contentDigest === COMMITTED_DIGESTS[kind] &&
        answer.selection === null &&
        (Object.keys(want) as (keyof typeof want)[]).every((k) => c[k] === want[k]);
      if (ok) committed++;
      return ok ? 'ok' : 'answer-mismatch';
    };
    const isDuplicate = (r: Write, of: Receipt): OutcomeCode => {
      if (!r.ok) return 'access-refused';
      const { answer, revision, summary: s } = r.value;
      const ok =
        answer.kind === 'duplicate' &&
        sameReceipt(answer.receipt, of) &&
        revision === of.revision &&
        summaryAt(s, of.revision, true);
      if (ok) duplicates++;
      return ok ? 'ok' : 'answer-mismatch';
    };
    /** A refusal that the writer delivered: the revision stays, and the summary vouches for it. */
    const isRefusal = (
      r: Write,
      code: string,
      storeCode: string | null,
      revision: number
    ): OutcomeCode => {
      if (!r.ok) return 'access-refused';
      const { answer, summary: s } = r.value;
      const ok =
        answer.kind === 'refused' &&
        answer.code === code &&
        answer.storeCode === storeCode &&
        answer.field === null &&
        answer.revision === revision &&
        r.value.revision === revision &&
        summaryAt(s, revision, revision > 1);
      if (ok) answersRefused++;
      return ok ? 'ok' : 'answer-mismatch';
    };
    /** A call that the grant boundary refused before any backend call. */
    const isAdmissionRefusal = (
      r: { ok: true } | { ok: false; failure: string; stage: string },
      failure: string
    ): OutcomeCode =>
      !r.ok && r.failure === failure && r.stage === 'admission' ? 'ok' : 'answer-mismatch';
    const committedReceipt = (r: Write): Receipt => {
      if (!r.ok || r.value.answer.kind !== 'committed') throw new Error('receipt');
      return r.value.answer.receipt;
    };
    const request = (revision: number) => ({
      sheet: 0,
      revision,
      generation: 0,
      after: null,
      area: { r0: 0, c0: 0, r1: 1_048_575, c1: 16_383 },
      maxCells: PAGE_CELLS,
    });
    function verify(page: ViewPage, revision: number, state: PageState): boolean {
      if (
        !page.ok ||
        page.revision !== revision ||
        page.generation !== 0 ||
        page.sheet !== 0 ||
        page.sequence !== 0 ||
        page.next !== null ||
        page.cells.length !== CELLS.length
      )
        return false;
      let seen = 0;
      let stale = 0;
      for (const [i, cell] of page.cells.entries()) {
        const [row, col, stored, formula] = CELLS[i]!;
        const value = row === 1 && col === 1 ? state.b2 : stored;
        const isStale = formula && state.stale;
        if (
          cell.row !== row ||
          cell.col !== col ||
          cell.formula !== formula ||
          cell.stale !== isStale ||
          cell.origin !== 'stored' ||
          cell.value.kind !== typeof value ||
          !('value' in cell.value) ||
          cell.value.value !== value
        )
          return false;
        seen++;
        if (cell.stale) stale++;
      }
      cells += seen;
      staleCells += stale;
      return true;
    }
    const page = async (
      step: string,
      revision: number,
      state: PageState,
      at = handle,
      as = token
    ) => {
      const result = await access.read(at, as, request(revision));
      finish(
        step,
        !result.ok
          ? 'access-refused'
          : result.value.revision === revision && verify(result.value.page, revision, state)
            ? 'ok'
            : 'page-mismatch'
      );
    };
    const edited: PageState = { b2: 4, stale: true };
    const stored: PageState = { b2: 2, stale: false };

    const save = (kind: 'plain' | 'stale-save', revision: number, unattended = false, as = token) =>
      access.save(handle, as, {
        kind,
        unattended,
        revision,
        maxOutputBytes: SAVE_MAX_OUTPUT_BYTES,
        signal: rig.signal,
      });
    /** A copy that passed its rules, and `also` when given; its bytes count once. */
    const delivered = (
      step: string,
      copy: DeliveredCopy | OutcomeCode,
      also: (c: DeliveredCopy) => boolean = () => true
    ): DeliveredCopy => {
      if (typeof copy === 'string') {
        finish(step, copy);
        throw new Error('copy');
      }
      finish(step, also(copy) ? 'ok' : 'copy-mismatch');
      copyBytes += copy.bytes.byteLength;
      return copy;
    };
    /**
     * Close the session, then open `copy` as the input of a new session of a new document, on a
     * new worker. The copy is read there only, as a store of revision 1 that was never evaluated.
     */
    const reopen = async (copy: DeliveredCopy, stale: boolean) => {
      const closedFirst = await access.close(handle);
      finish(
        'close-first',
        first(
          [closedFirst.ok, 'access-refused'],
          [access.counters().sessionsOpen === 0, 'counter-mismatch'],
          [rig.events.some((e) => e.kind === 'worker-retired'), 'counter-mismatch']
        )
      );
      const registeredCopy = host.registerDocument(tenant);
      if (!registeredCopy.ok) throw new Error('register');
      const copyToken = grant(principal, EDIT_OPS, registeredCopy.value);
      reopenBytes = copy.bytes.byteLength;
      opens++;
      const reopened = await access.open({
        tenant,
        principal,
        document: registeredCopy.value,
        token: copyToken,
        upload: chunked(copy.bytes),
      });
      if (!reopened.ok) {
        finish('reopen', 'access-refused');
        throw new Error('reopen');
      }
      const r = reopened.value;
      const sampled = await rig.sample('reopen');
      evaluations = Math.max(evaluations, r.summary.evaluations);
      finish(
        'reopen',
        first(
          [rig.launches() === 2, 'launch-mismatch'],
          [sampled.workerGroups === 1, 'sample-mismatch'],
          [
            r.revision === 1 &&
              summaryAt(r.summary, 1, stale) &&
              HEX32.test(r.handle.generation) &&
              r.handle.generation !== generation,
            'answer-mismatch',
          ]
        )
      );
      closing = r.handle;
      return { handle: r.handle, token: copyToken };
    };

    switch (id) {
      case 'edit-receipts': {
        const edit = setB2(1, 1, 4);
        const applied = await write(edit);
        finish('edit', isCommitted(applied, 1, 'edit', 1, true));
        const receipt = committedReceipt(applied);
        // The same bytes again: the receipt window answers, and nothing applies twice.
        finish('duplicate', isDuplicate(await write(edit), receipt));
        // The same request id with other content.
        finish('request-reused', isRefusal(await write(setB2(1, 1, 5)), 'request-reused', null, 2));
        // The next request id on the old base revision.
        finish('stale-revision', isRefusal(await write(setB2(2, 1, 6)), 'stale-revision', null, 2));
        await page('page-fresh', 2, edited);
        finish(
          'page-stale-refused',
          isAdmissionRefusal(await access.read(handle, token, request(1)), 'invalid-request')
        );
        // One command with a valid edit and an unreadable formula: nothing applies.
        const atomic = command({
          requestId: 2,
          baseRevision: 2,
          kind: 'edit',
          ops: [
            { op: 'setCellValue', sheet: 'Items', ref: 'B2', value: { type: 'number', value: 9 } },
            {
              op: 'setCellValue',
              sheet: 'Items',
              ref: 'C2',
              value: { type: 'formula', text: 'B2*(' },
            },
          ],
        });
        finish(
          'atomic-refused',
          isRefusal(await write(atomic), 'store-refused', 'unreadable-formula', 2)
        );
        await page('page-unchanged', 2, edited);
        break;
      }
      case 'history': {
        finish('edit', isCommitted(await write(setB2(1, 1, 4)), 1, 'edit', 1, true));
        const undo = await write(command({ requestId: 2, baseRevision: 2, kind: 'undo' }));
        finish('undo', isCommitted(undo, 2, 'undo', 2, true));
        await page('page-undo', 3, { b2: 2, stale: true });
        const redo = await write(command({ requestId: 3, baseRevision: 3, kind: 'redo' }));
        finish('redo', isCommitted(redo, 3, 'redo', 3, true));
        await page('page-redo', 4, edited);
        break;
      }
      case 'owner-refusal': {
        const other = grant('other-editor', EDIT_OPS);
        finish(
          'owner-refused',
          isAdmissionRefusal(await write(setB2(1, 1, 4), other), 'wrong-principal')
        );
        const readOnly = grant(principal, ['workbook.read']);
        finish(
          'grant-refused',
          isAdmissionRefusal(await write(setB2(1, 1, 4), readOnly), 'operation-not-granted')
        );
        await page('page-unchanged', 1, stored);
        break;
      }
      case 'revocation': {
        finish('edit', isCommitted(await write(setB2(1, 1, 4)), 1, 'edit', 1, true));
        finish('revoked', host.revokeGrant(token) ? 'ok' : 'answer-mismatch');
        finish('write-refused', isAdmissionRefusal(await write(setB2(2, 2, 5)), 'revoked'));
        finish(
          'read-refused',
          isAdmissionRefusal(await access.read(handle, token, request(2)), 'revoked')
        );
        break;
      }
      case 'recover': {
        const edit = setB2(1, 1, 4);
        const applied = await write(edit);
        finish('edit', isCommitted(applied, 1, 'edit', 1, true));
        const receipt = committedReceipt(applied);
        await rig.loseWorker();
        finish(
          'worker-lost',
          first(
            [rig.launches() === 1, 'launch-mismatch'],
            [rig.events.some((e) => e.kind === 'worker-retired'), 'counter-mismatch']
          )
        );
        // The host retries the same bytes. The write finds no resident session, restores it
        // once from the checkpoint and the journal, and the receipt window answers.
        const retry = await write(edit);
        const c = access.counters();
        finish(
          'recover',
          first(
            [retry.ok, 'access-refused'],
            [rig.launches() === 2, 'launch-mismatch'],
            [(await rig.sample('recover')).workerGroups === 1, 'sample-mismatch'],
            // No second upload: the open bytes and the backend open happened once.
            [
              c.uploadBytes === upload.byteLength && c.uploadChunks === 2 && c.backendOpens === 1,
              'counter-mismatch',
            ]
          )
        );
        finish('retry', isDuplicate(retry, receipt));
        await page('page-recovered', 2, edited);
        break;
      }
      case 'save-unchanged': {
        const copy = delivered('save', await readCopy(await save('plain', 1), unchangedCopy(1)));
        // The same revision of the same session saves the same package: the same bytes.
        delivered(
          'save-again',
          await readCopy(await save('plain', 1), unchangedCopy(1)),
          (c) => c.sha256 === copy.sha256 && c.bytes.byteLength === copy.bytes.byteLength
        );
        // A grant without `output.deliver` is refused at admission: nothing runs.
        finish(
          'save-not-granted',
          isSaveRefusal(
            await save('plain', 1, false, grant(principal, EDIT_OPS)),
            'operation-not-granted',
            'admission'
          )
        );
        await page('page-unchanged', 1, stored);
        const r = await reopen(copy, false);
        await page('page-reopened', 1, stored, r.handle, r.token);
        break;
      }
      case 'save-stale': {
        finish('edit', isCommitted(await write(setB2(1, 1, 4)), 1, 'edit', 1, true));
        // `calcOnSave` is absent in the input, so it is true (18.2.2): an edit with no
        // calculation needs one before a plain save. Only the caller can choose.
        finish(
          'save-required',
          isSaveRefusal(
            await save('plain', 2),
            'calculation-required',
            'execution',
            CALCULATION_OFFERS
          )
        );
        // No person can confirm a stale copy for an unattended caller.
        finish(
          'unattended-refused',
          isSaveRefusal(await save('stale-save', 2, true), 'unattended-stale', 'admission')
        );
        const copy = delivered(
          'stale-save',
          await readCopy(await save('stale-save', 2), keptCopy(2))
        );
        await page('page-edited', 2, edited);
        // The copy keeps the edited value and the prior caches, and records incomplete
        // calculation: its formulas open stale.
        const r = await reopen(copy, true);
        await page('page-reopened', 1, edited, r.handle, r.token);
        break;
      }
      case 'save-history': {
        const edit = setB2(1, 1, 4);
        const applied = await write(edit);
        finish('edit', isCommitted(applied, 1, 'edit', 1, true));
        const receipt = committedReceipt(applied);
        const copy = delivered(
          'stale-save',
          await readCopy(await save('stale-save', 2), keptCopy(2))
        );
        // A save changes no receipt and no history: the retry is the same duplicate, and the
        // undo of the edit commits on the next revision.
        finish('retry', isDuplicate(await write(edit), receipt));
        const undo = await write(command({ requestId: 2, baseRevision: 2, kind: 'undo' }));
        finish('undo', isCommitted(undo, 2, 'undo', 2, true));
        await page('page-undo', 3, { b2: 2, stale: true });
        // Another revision with another B2 value: other bytes.
        delivered(
          'save-undo',
          await readCopy(await save('stale-save', 3), keptCopy(3)),
          (c) => c.sha256 !== copy.sha256
        );
        // The facade delivered revision 3 last: a save of revision 2 is refused before any call.
        finish(
          'save-old-revision',
          isSaveRefusal(await save('stale-save', 2), 'stale-revision', 'admission')
        );
        break;
      }
    }
    const last = await rig.sample('before-close');
    const closed = await access.close(closing);
    const c = access.counters();
    const e = c.edits;
    const sv = c.saves;
    if (e === undefined || sv === undefined) throw new Error('edits');
    const activeDecisions = host.counters().activeDecisions;
    Object.assign(counts, {
      evaluations,
      cells,
      staleCells,
      committed,
      duplicates,
      answersRefused,
      writes: e.writes,
      writesRefused: e.writesRefused,
      writesDelivered: e.writesDelivered,
      writesUncertain: e.writesUncertain,
      writesAborted: e.writesAborted,
      writesPending: e.writesPending,
      backendWrites: e.backendWrites,
      commitChecks: e.commitChecks,
      reads: c.reads,
      readsRefused: c.readsRefused,
      pagesDelivered: c.pagesDelivered,
      pagesDiscarded: c.pagesDiscarded,
      backendOpens: c.backendOpens,
      backendReads: c.backendReads,
      backendCloses: c.backendCloses,
      closeFailures: c.backendCloseFailures,
      uploadBytes: c.uploadBytes,
      uploadChunks: c.uploadChunks,
      sessionsOpen: c.sessionsOpen,
      readsInFlight: c.readsInFlight,
      activeDecisions,
      admission: c.stageChecks.admission,
      staging: c.stageChecks.staging,
      execution: c.stageChecks.execution,
      publication: c.stageChecks.publication,
      delivery: c.stageChecks.delivery,
      saves: sv.saves,
      savesRefused: sv.savesRefused,
      backendSaves: sv.backendSaves,
      copiesDelivered: sv.copiesDelivered,
      copiesCompleted: sv.copiesCompleted,
      copiesStopped: sv.copiesStopped,
      copiesReleased: sv.copiesReleased,
      bytesDelivered: sv.bytesDelivered,
      copyBytes,
      reopenBytes,
    });
    finish(
      'close',
      first(
        [closed.ok, 'access-refused'],
        [last.workerGroups === 1, 'sample-mismatch'],
        [
          evaluations === 0 &&
            activeDecisions === 0 &&
            c.sessionsOpen === 0 &&
            c.readsInFlight === 0 &&
            e.writesPending === 0 &&
            e.writesUncertain === 0 &&
            e.writesAborted === 0 &&
            e.backendWrites === committed + duplicates + answersRefused &&
            e.commitChecks === committed &&
            c.backendCloseFailures === 0 &&
            c.backendCloses === opens &&
            c.backendOpens === opens &&
            c.uploadBytes === upload.byteLength + reopenBytes &&
            c.uploadChunks === 2 * opens &&
            c.pagesDiscarded === 0 &&
            c.pagesDelivered * PAGE_CELLS === cells &&
            // Every copy that reached the host was read to its end, in one chunk, and released,
            // and the facade counted the bytes that the exercise counted.
            sv.savesActive === 0 &&
            sv.copiesStopped === 0 &&
            sv.copiesCompleted === sv.copiesDelivered &&
            sv.copiesReleased === sv.copiesDelivered &&
            sv.chunksDelivered === sv.copiesDelivered &&
            sv.bytesDelivered === copyBytes,
          'counter-mismatch',
        ]
      )
    );
    pass = true;
  } catch {
    // No failure text from a workbook, a session or the host enters a study.
    pass = false;
  } finally {
    rig.signal.removeEventListener('abort', stop);
    await access.dispose();
  }
  return { case: id, steps, counts, pass };
};
