// The five isolated, opt-in read cases. Only the worker opens the package. The supervisor reads
// fixed fixture bytes and compares the returned page with independent constants for x:c, x:f and
// x:v (ECMA-376 Part 1, 18.3.1.4 CT_Cell, 18.3.1.40 CT_CellFormula, 18.3.1.96 ST_Xstring).
import { createHash } from 'node:crypto';
import { createHostAuthority } from '../../packages/server/src/authority/authority';
import { attachWorkbookReads } from '../../packages/server/src/workbook-access/supervised-reads';
import type { ViewCursor, ViewPage } from '../../packages/server/src/workbook/protocol';
import { readRegularFile } from '../server-isolation/bounded-read';
import type { Exercise, ExerciseStep } from './exercise-types';

const digest = '34e9cf8b6d2172489b3b0d1a10e08b087bead8cabcfeb2bd4e875b34e946b8d3';
const expected = [
  [0, 0, 'Item'],
  [0, 1, 'Quantity'],
  [0, 2, 'Price'],
  [0, 3, 'Total'],
  [1, 0, 'A'],
  [1, 1, 2],
  [1, 2, 5],
  [1, 3, 10],
  [2, 0, 'B'],
  [2, 1, 3],
  [2, 2, 7],
  [2, 3, 21],
  [3, 3, 31],
] as const;

export const exercise: Exercise = async (rig) => {
  const { caseId: id } = rig;
  const steps: ExerciseStep[] = [];
  const counts: Record<string, number> = {};
  const finish = (step: string, success: boolean) => {
    const ok = success && !rig.signal.aborted;
    steps.push({ step, outcome: ok ? 'ok' : 'failed' });
    if (!ok) throw new Error('step');
  };
  const host = createHostAuthority({
    clock: { now: () => 1_000_000 + Math.floor(rig.now() / 1000) },
  });
  const supervisor = rig.compose({ handoff: async () => ({ kind: 'handed-off' }) });
  const access = attachWorkbookReads(host, supervisor);
  const stop = () => {
    void access.dispose();
  };
  rig.signal.addEventListener('abort', stop, { once: true });
  let pass = false;
  try {
    const bytes = readRegularFile('fixtures/items/items-manual.xlsx', 4096);
    const tenant = 'tenant-a';
    const principal = 'reader';
    const registered = host.registerDocument(tenant);
    if (
      !bytes.ok ||
      !registered.ok ||
      createHash('sha256').update(bytes.bytes).digest('hex') !== digest
    )
      throw new Error('input');
    const document = registered.value;
    const grant = (owner: string) => {
      const result = host.issueGrant({
        tenant,
        principal: owner,
        scope: { document, operations: ['workbook.read'] },
        expiresAt: 1_300_000,
      });
      if (!result.ok) throw new Error('grant');
      return result.value.token;
    };
    const token = grant(principal);
    const upload = bytes.bytes;
    finish('open', rig.launches() === 0 && access.counters().sessionsOpen === 0);
    const session = await access.open({
      tenant,
      principal,
      document,
      token,
      upload: {
        declaredBytes: upload.byteLength,
        chunks: (async function* () {
          yield upload.subarray(0, 7);
          yield upload.subarray(7);
        })(),
      },
    });
    if (!session.ok) {
      finish('load', false);
      throw new Error('load');
    }
    const { handle, summary, revision } = session.value;
    const loaded = await rig.sample('load');
    counts.evaluations = summary.evaluations;
    finish(
      'load',
      loaded.workerGroups === 1 &&
        rig.launches() === 1 &&
        revision === 1 &&
        summary.revision === revision &&
        summary.generation === 0 &&
        summary.evaluations === 0 &&
        summary.sheets === 1 &&
        summary.formulaCells === null &&
        !summary.workbookStale &&
        summary.staleSheets === 0
    );
    let offset = 0,
      pages = 0,
      formulas = 0;
    let after: ViewCursor | null = null;
    const request = (maxCells: number) => ({
      sheet: 0,
      revision,
      generation: 0,
      after,
      area: { r0: 0, c0: 0, r1: 1_048_575, c1: 16_383 },
      maxCells,
    });
    function verify(page: ViewPage, size: number): boolean {
      if (
        !page.ok ||
        page.revision !== revision ||
        page.generation !== 0 ||
        page.sheet !== 0 ||
        page.sequence !== pages ||
        page.cells.length !== size
      )
        return false;
      for (const cell of page.cells) {
        const want = expected[offset++];
        if (!want) return false;
        const [row, col, value] = want;
        const formula = row > 0 && col === 3;
        if (
          cell.row !== row ||
          cell.col !== col ||
          cell.formula !== formula ||
          cell.stale ||
          cell.origin !== 'stored' ||
          cell.value.kind !== typeof value ||
          !('value' in cell.value) ||
          cell.value.value !== value
        )
          return false;
        if (cell.formula) formulas++;
      }
      pages++;
      after = page.next;
      return after === null
        ? offset === expected.length
        : after.sequence === pages && offset < expected.length;
    }
    const read = async (step: string, size: number, recover = false) => {
      const result = await access.read(handle, token, request(size));
      if (recover)
        finish(
          'recover',
          result.ok && rig.launches() === 2 && (await rig.sample('recover')).workerGroups === 1
        );
      finish(
        step,
        result.ok && result.value.revision === revision && verify(result.value.page, size)
      );
    };
    switch (id) {
      case 'stored-values':
        finish(
          'summary',
          access.counters().backendReads === 0 && access.counters().pagesDelivered === 0
        );
        await read('read', 13);
        break;
      case 'read-pages': {
        await read('page-first', 4);
        await read('page-next', 4);
        await read('page-cut', 5);
        const refused = await access.read(handle, token, { ...request(1), revision: 2 });
        finish(
          'stale-revision',
          !refused.ok && refused.failure === 'invalid-request' && refused.stage === 'admission'
        );
        break;
      }
      case 'owner-refusal': {
        const refused = await access.read(handle, grant('other-reader'), request(1));
        finish(
          'owner-refused',
          !refused.ok && refused.failure === 'wrong-principal' && refused.stage === 'admission'
        );
        break;
      }
      case 'recover':
        await read('read', 8);
        await rig.loseWorker();
        finish(
          'worker-lost',
          rig.launches() === 1 && rig.events.some((e) => e.kind === 'worker-retired')
        );
        await read('read-again', 5, true);
        break;
      case 'revocation': {
        finish('revoked', host.revokeGrant(token));
        const refused = await access.read(handle, token, request(1));
        finish(
          'read-refused',
          !refused.ok && refused.failure === 'revoked' && refused.stage === 'admission'
        );
        break;
      }
    }
    const last = await rig.sample('before-close');
    const closed = await access.close(handle);
    const c = access.counters();
    const activeDecisions = host.counters().activeDecisions;
    Object.assign(counts, {
      cells: offset,
      formulaCells: formulas,
      pages,
      activeDecisions,
      uploadBytes: c.uploadBytes,
      uploadChunks: c.uploadChunks,
      backendOpens: c.backendOpens,
      backendReads: c.backendReads,
      backendCloses: c.backendCloses,
      closeFailures: c.backendCloseFailures,
      sessionsOpen: c.sessionsOpen,
      readsInFlight: c.readsInFlight,
      pagesDelivered: c.pagesDelivered,
      pagesDiscarded: c.pagesDiscarded,
      readsRefused: c.readsRefused,
      admission: c.stageChecks.admission,
      staging: c.stageChecks.staging,
      execution: c.stageChecks.execution,
      publication: c.stageChecks.publication,
      delivery: c.stageChecks.delivery,
    });
    finish(
      'close',
      last.workerGroups === 1 &&
        closed.ok &&
        activeDecisions === 0 &&
        c.sessionsOpen === 0 &&
        c.readsInFlight === 0 &&
        c.backendCloseFailures === 0 &&
        c.backendCloses === 1 &&
        c.uploadBytes === upload.byteLength &&
        c.uploadChunks === 2 &&
        c.backendOpens === 1 &&
        c.pagesDelivered === pages &&
        c.pagesDiscarded === 0 &&
        (pages === 0 ? c.backendReads === 0 : formulas === 3)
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
