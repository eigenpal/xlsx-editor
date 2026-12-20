import type { EditorConnectionState } from '../../../packages/core/src/editor/connected-editor';
import type {
  ConnectionCommand,
  ConnectionOp,
} from '../../../packages/core/src/editor/connection/types';
import type { TransportStatus } from '../transport/browser-transport';

type Readiness = Pick<EditorConnectionState, 'mirror' | 'ended'> & {
  connection: Pick<EditorConnectionState['connection'], 'phase' | 'error'>;
};

export function recovery(view: Readiness, transport: Pick<TransportStatus, 'state' | 'reason'>) {
  const { phase, error } = view.connection;
  if (phase === 'unauthorized')
    return {
      reason: 'Access ended. Check any unconfirmed edits before you close this session.',
      retry: null,
    };
  if (
    view.ended ||
    view.mirror === 'diverged' ||
    phase === 'disposed' ||
    transport.state === 'closed'
  )
    return {
      reason: 'This session cannot continue. Check any unconfirmed edits, then end the session.',
      retry: null,
    };
  if (transport.state === 'down')
    return {
      reason:
        transport.reason === 'capacity'
          ? 'The connection reached a size limit. Retry sends the same pending edits. You can also end this session.'
          : 'The connection stopped. Retry to check pending edits with the server.',
      retry: 'connect' as const,
    };
  if (phase === 'resync-required' || phase === 'failed')
    return {
      reason:
        error === 'closed'
          ? 'The server closed the session. Retry to check which edits it confirmed.'
          : 'The session needs to reconnect. Retry to check which edits the server confirmed.',
      retry: transport.state === 'open' ? ('resync' as const) : null,
    };
  return null;
}

function displayEdit(op: ConnectionOp): string {
  if (op.op === 'clearValues') return 'Clear contents';
  const { value } = op;
  switch (value.type) {
    case 'empty':
      return 'Clear cell';
    case 'date':
      return value.iso;
    case 'formula':
      return '=' + value.text;
    case 'boolean':
      return value.value ? 'TRUE' : 'FALSE';
    case 'string':
      return value.value;
    default:
      return String(value.value);
  }
}

// Show one full input at a time. Never interpret text as markup or a link.
export function describeCommand(command: ConnectionCommand, index: number) {
  if (command.kind !== 'edit')
    return { target: command.kind === 'undo' ? 'Undo' : 'Redo', input: '', count: 1 };
  const op = command.ops[index];
  if (!op) return { target: 'Edit', input: '', count: 1 };
  const kind = op.op === 'setCellValue' && op.value.type === 'string' ? ' · Text' : '';
  return {
    target: op.sheet + '!' + op.ref + kind,
    input: displayEdit(op),
    count: command.ops.length,
  };
}

export function savedNotice(message: string, revision: number, kept: number) {
  return kept
    ? message +
        ' Only confirmed edits through revision ' +
        revision +
        ' are in the copy. Review unconfirmed edits below.'
    : message;
}
