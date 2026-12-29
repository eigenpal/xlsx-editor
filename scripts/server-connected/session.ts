// The host issues a document grant and binds one session to a synthetic
// workbook. It never accepts a path or an upload from the browser. The
// worksheet order follows the pinned x:sheet (CT_Sheet, ECMA-376 Part 1,
// 18.2.19). The calculation mode comes from x:calcPr (CT_CalcPr, 18.2.2)
// through the summary of the open.
import { createHostAuthority } from '../../packages/server/src/authority/authority';
import { attachWorkbookEdits } from '../../packages/server/src/workbook-access/supervised-edits';
import type { WorkbookSupervisor } from '../../packages/server/src/supervisor/supervisor';
import { QUANTITY_MAX_OUTPUT_BYTES } from '../server-quantity/fixture';
import { SESSION_MS } from './cases';
import { CONNECTED_INPUT, connectedInput } from './items';
import { startConnectedServer, type ConnectedServerOptions } from './transport/host-server';

export async function connectItems(
  supervisor: WorkbookSupervisor,
  options: Pick<ConnectedServerOptions, 'allowedOrigin' | 'port' | 'onDetach' | 'limits'>
) {
  const pristine = connectedInput();
  if (!pristine) throw new Error('fixture');
  const tenant = 'session';
  const principal = 'owner';
  const clock = { now: () => Date.now() };
  const authority = createHostAuthority({ clock });
  const registered = authority.registerDocument(tenant);
  if (!registered.ok) throw new Error('document');
  const document = registered.value;
  const issued = authority.issueGrant({
    tenant,
    principal,
    scope: {
      document,
      operations: ['workbook.read', 'workbook.edit', 'workbook.calculate', 'output.deliver'],
    },
    expiresAt: clock.now() + SESSION_MS,
  });
  if (!issued.ok) throw new Error('grant');
  const token = issued.value.token;
  const edits = attachWorkbookEdits(authority, supervisor);
  const opened = await edits.open({
    token,
    tenant,
    principal,
    document,
    upload: {
      declaredBytes: pristine.byteLength,
      chunks: (async function* () {
        yield pristine.slice();
      })(),
    },
  });
  if (!opened.ok) {
    authority.disposeTenant(tenant);
    throw new Error('open-' + opened.failure);
  }
  const { handle, summary, revision } = opened.value;
  let active = true;
  const release = async () => {
    if (!active) return;
    active = false;
    try {
      await edits.close(handle);
    } finally {
      authority.disposeTenant(tenant);
    }
  };
  try {
    const server = await startConnectedServer({
      ...options,
      // Match the output reservation of the supervised quantity check, which has the same cells.
      limits: {
        ...options.limits,
        maxSaveBytes: Math.min(
          options.limits?.maxSaveBytes ?? QUANTITY_MAX_OUTPUT_BYTES,
          QUANTITY_MAX_OUTPUT_BYTES
        ),
      },
      pristine,
      // One local reader owns the synthetic workbook. Its audit permission
      // expires with the editor grant, including for every page delivery.
      watches: { audit: () => (active ? 'allow' : 'revoked') },
      host: {
        handle,
        edits,
        revision,
        summary,
        sheets: ['Items'],
        grant: () => (active ? token : null),
        sourceSha256: CONNECTED_INPUT.sha256,
      },
    });
    return {
      url: server.url,
      counters: server.counters,
      async close() {
        try {
          await server.close();
        } finally {
          await release();
        }
      },
    };
  } catch (error) {
    await release();
    throw error;
  }
}
