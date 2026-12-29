import type { EditorConnectionState } from '../../../packages/core/src/editor/connected-editor';
import type {
  ConnectionCommand,
  ConnectionOp,
} from '../../../packages/core/src/editor/connection/types';
import { mightHaveApplied } from '../../../packages/core/src/editor/connection/inputs';
import { displayName } from '../../../packages/core/src/editor/cell-input';
import { formatCellRef } from '../../../packages/core/src/store/cell-ref';
import { parseRange, type CellRange } from '../../../packages/core/src/layout/panes';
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

/**
 * Whether the page still waits for an answer about its edits. It starts with a problem, or when
 * the connection drops with an edit that waits. It ends when the session is online again.
 */
export const awaitsAnswer = (was: boolean, problem: boolean, online: boolean, pending: number) =>
  problem || (!online && (was || pending > 0));

type Reason = EditorConnectionState['unconfirmed'][number]['reason'];

/** The writer did not apply these edits, and it cannot apply them later. */
const NOT_APPLIED: ReadonlySet<Reason> = new Set([
  'malformed',
  'too-large',
  'unsupported-operation',
  'internal-operation',
  'mixed-sheets',
  'too-many-ranges',
  'stale-revision',
  'store-refused',
  'write-capacity',
  'history-base-changed',
]);
export const UNKNOWN_OUTCOME = 'The server might have applied this edit.';

export const notApplied = (reason: Reason) => NOT_APPLIED.has(reason);

const FULL =
  'Select Calculate, then Save copy. A new session in this example starts with the original workbook.';

/** The next step after a refusal for room. Only a smaller command can fit in the same session. */
function roomAdvice(command: ConnectionCommand): string {
  if (command.kind !== 'edit') return 'The session has no room for this step. ' + FULL;
  if (command.ops.length > 1)
    return 'Try fewer cells at a time. If one cell does not fit, the session is full. ' + FULL;
  const op = command.ops[0];
  const text = op?.op === 'setCellValue' && ['string', 'formula'].includes(op.value.type);
  return text
    ? 'The session has no room for this cell. Try a shorter text or save the confirmed changes. ' +
        FULL
    : 'The session has no room for this change. ' + FULL;
}

/** What a kept edit means for the workbook. Never call an unknown outcome a refusal. */
export function keptReason(reason: Reason, command: ConnectionCommand): string {
  if (reason === 'write-capacity')
    return 'The server did not apply this edit. ' + roomAdvice(command);
  if (reason === 'history-base-changed')
    return 'This step was not sent, because an earlier edit was not applied.';
  const code = reason.replaceAll('-', ' ');
  if (notApplied(reason)) return 'The server did not apply this edit · ' + code;
  return (mightHaveApplied(reason) ? UNKNOWN_OUTCOME + ' · ' : 'Kept for review · ') + code;
}

/** What the user loses with the session, or null when nothing is waiting. */
export function endQuestion(
  view: {
    readonly saving: boolean;
    readonly pending: readonly { state: 'queued' | 'in-flight' }[];
    readonly unconfirmed: readonly { reason: Reason }[];
  },
  draft: boolean
): string | null {
  const refused = view.unconfirmed.filter((u) => notApplied(u.reason)).length;
  const sent = view.pending.some((p) => p.state === 'in-flight');
  if (sent || view.saving || refused < view.unconfirmed.length)
    return 'End the session and discard local drafts and unconfirmed edits? The server might have applied a pending edit.';
  const lost = [
    ...(draft ? ['the open draft'] : []),
    ...(view.pending.length ? ['the edits that wait to be sent'] : []),
    ...(refused ? ['the edits that the server did not apply'] : []),
  ];
  return lost.length ? 'End the session and discard ' + lost.join(' and ') + '?' : null;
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

/** File text on one line: no line breaks, control characters or direction marks, and cut. */
const plain = (text: string) => displayName(text.replace(/\s+/g, ' '));

/** Join single cells into rectangles, row by row. A reference that does not parse stays as text. */
function joinCells(refs: readonly string[]): string[] {
  const cells: CellRange[] = [];
  const other: string[] = [];
  for (const ref of refs) {
    const range = parseRange(ref);
    if (range) cells.push({ ...range });
    else other.push(plain(ref));
  }
  cells.sort((a, b) => a.firstRow - b.firstRow || a.firstCol - b.firstCol);
  const rows: CellRange[] = [];
  for (const c of cells) {
    const last = rows.at(-1);
    if (
      last?.firstRow === c.firstRow &&
      last.lastRow === c.lastRow &&
      last.lastCol + 1 === c.firstCol
    )
      rows[rows.length - 1] = { ...last, lastCol: c.lastCol };
    else rows.push(c);
  }
  // The last rectangle of each pair of columns, by its place in `blocks`.
  const open = new Map<string, number>();
  const blocks: CellRange[] = [];
  for (const r of rows) {
    const columns = r.firstCol + ':' + r.lastCol;
    const at = open.get(columns);
    const above = at === undefined ? undefined : blocks[at]!;
    if (above && above.lastRow + 1 === r.firstRow) blocks[at!] = { ...above, lastRow: r.lastRow };
    else open.set(columns, blocks.push(r) - 1);
  }
  return [
    ...blocks.map((b) => {
      const first = formatCellRef({ row: b.firstRow, col: b.firstCol });
      const last = formatCellRef({ row: b.lastRow, col: b.lastCol });
      return first === last ? first : first + ':' + last;
    }),
    ...other,
  ];
}

/** The most ranges that a question lists for one sheet. The panel shows every cell. */
const MAX_LISTED = 8;

function describeCells(ops: readonly ConnectionOp[]): string {
  const sheets = new Map<string, string[]>();
  for (const { sheet, ref } of ops) {
    const refs = sheets.get(sheet);
    if (refs) refs.push(ref);
    else sheets.set(sheet, [ref]);
  }
  return [...sheets]
    .map(([sheet, refs]) => {
      const ranges = joinCells(refs);
      const more = ranges.length - MAX_LISTED;
      const name = plain(sheet);
      // Quotes keep a name with spaces or punctuation apart from the words around it.
      const label = /^[\p{L}\p{N}_]+$/u.test(name) ? name : "'" + name.replaceAll("'", "''") + "'";
      return (
        label +
        '!' +
        ranges.slice(0, MAX_LISTED).join(', ') +
        (more > 0 ? ' and ' + more + ' more ' + (more === 1 ? 'range' : 'ranges') : '')
      );
    })
    .join('; ');
}

/** What a command does and to which cells, as one line of plain text for each action. */
export function describeAction(command: ConnectionCommand): string {
  if (command.kind !== 'edit') return command.kind === 'undo' ? 'Undo one step' : 'Redo one step';
  const clears = (op: ConnectionOp) => op.op === 'clearValues' || op.value.type === 'empty';
  const cleared = command.ops.filter(clears);
  const entered = command.ops.filter((op) => !clears(op));
  const lines: string[] = [];
  const [op] = entered;
  if (op) {
    const text = op.op === 'setCellValue' && op.value.type === 'string';
    const value = plain(displayEdit(op));
    lines.push(
      'Enter ' +
        (entered.length > 1
          ? entered.length + ' values'
          : text
            ? 'the text "' + value + '"'
            : value) +
        ' in ' +
        describeCells(entered)
    );
  }
  if (cleared.length) lines.push('Clear contents of ' + describeCells(cleared));
  return lines.join('\n');
}

/** The question before a local copy goes. It names the record that the reader saw. */
export function dismissQuestion(position: string, reason: Reason, command: ConnectionCommand) {
  const refused = notApplied(reason);
  const outcome = refused
    ? 'The server did not apply this edit. '
    : mightHaveApplied(reason)
      ? UNKNOWN_OUTCOME + ' '
      : '';
  return (
    'Dismiss ' +
    (refused ? 'refused ' : 'unconfirmed ') +
    position +
    '?\n\n' +
    (describeAction(command) + '\n\n') +
    (outcome + 'This removes only the local copy. It does not change the workbook.')
  );
}

export function savedNotice(message: string, revision: number, kept: number) {
  return kept
    ? message +
        ' Only confirmed edits through revision ' +
        revision +
        ' are in the copy. Review the edits below.'
    : message;
}
