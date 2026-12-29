// A connected editor (server task 5.1, private trial): the host opts in with `connectEditor`,
// and the editing commands of the grid and the formula bar then go to the host's transport in
// place of the store. The local store is a mirror of the writer: it takes the smallest typed
// ops of a command (`setCellValue`, `x:c`, `CT_Cell`, ECMA-376 Part 1, 18.3.1.4) only after the
// writer's receipt, through `WorkbookDocumentStore.transact`, in receipt order, with the same
// history entry. Undo and redo take the same route. The mirror never takes results: they stay
// in the view of the session, read through the results hook.
//
// Rules:
// - Nothing local looks applied before its receipt. While an input waits, the shown values of
//   formulas are stale (`connectedStale`, `workbook-state.ts`), and results are not current.
// - The mirror applies a receipt only on the revision that it holds. Another revision, another
//   generation or a local refusal makes it `diverged`: edits are refused from then on, and the
//   host opens the workbook again. A late page or reply never overwrites a newer state.
// - A command that the route cannot send (a format, a clear of formats, a paste of copied cells, a
//   structure or sheet op, or more than `MAX_COMMAND_OPS` ops) is refused with a constant code,
//   never sent in part.
// - An editor that opens another workbook, or is destroyed, ends the session (`document-replaced`);
//   its later commands apply to the store as without a session.
// - The host saves through the `save` port; a local save is refused while the session holds the
//   workbook. A save that finishes after the session or the mirror moved is `not-current`.
// The host decodes and authorizes every message. Nothing is sent before `connectEditor`, and
// nothing is fetched or calculated without a call of the host or the user.

import { formatCellRef, parseCellRef, xmlPartOf } from '../store/index.ts';
import { coversFormulas, confirmedInput } from './connected-values.ts';
import { connectedText } from './connected-display.ts';
import type { NumberLocale } from '../cascade/index.ts';
import type { GridPoint } from '../contracts/index.ts';
import { afterListeners, editorCommand } from './command-boundary.ts';
import { reportListenerError, runListeners } from '../store/store/listener-error.ts';
import type { WorkbookDocumentStore, TransactOptions, WorkbookOp } from '../store/index.ts';
import { editingOf, type CellEditing } from './cell-editing.ts';
import type { XlsxEditorInstance } from './editor-instance.ts';
import type { EditRoute, EditTarget } from './editing-host.ts';
import type { EditResult } from './cell-input.ts';
import type { WaitingWrites } from './shown-cells.ts';
import { editorHostElement, hostTimers } from './host-realm.ts';
import { ConnectionController } from './connection/controller.ts';
import { MAX_COMMAND_OPS, MAX_UNCONFIRMED_INPUTS } from './connection/inputs.ts';
import { noteCarriedPaste } from './paste-below-table.ts';
import { confirmedCells } from './confirmed-cells.ts';
import { ConnectedCells, type CellChanges } from './connected-cells.ts';
import { OutcomeBook, type EditOutcomes } from './connected-outcomes.ts';
import { projectHistory, type ProjectedHistory } from './connected-history.ts';
import { historyDepth } from '../store/store/history-depth.ts';
import { protectionChecks } from '../store/store/sheet-protection.ts';
import { carryEntries, noteUnchanged, transactEntries } from './text-entries.ts';
import { ViewportFollower, type VisiblePanes } from './connection/viewport.ts';
import { MAX_VIEW_CELLS } from './connection/views.ts';
import type {
  CalculationState,
  CommandSize,
  ConnectionCell,
  ConnectionCommand,
  ConnectionOp,
  ConnectionRange,
  ConnectionScheduler,
  ConnectionNotice,
  ConnectionStatus,
  ConnectionTransport,
  InputSettlement,
  PublishedView,
} from './connection/types.ts';

/** The revision of a workbook after its open on the writer (server protocol `OPEN_REVISION`). */
const OPEN_REVISION = 1;
const MAX_GRID_ROW = 1_048_575;
const MAX_GRID_COL = 16_383;

/**
 * Why a connected command or the connection was refused, or why the session ended.
 *
 * @public
 */
export type EditorConnectionCode =
  | 'bad-options'
  | 'not-ready'
  | 'not-initial'
  | 'already-connected'
  | 'connected-unsupported'
  | 'mirror-diverged'
  | 'queue-full'
  | 'command-too-large'
  | 'unauthorized'
  | 'offline'
  | 'bad-view'
  | 'save-unavailable'
  | 'save-running'
  | 'pending-input'
  | 'save-refused'
  | 'save-failed'
  | 'not-current'
  | 'not-mirrored'
  | 'document-replaced'
  | 'disconnected';

/**
 * Whether the local store holds the writer's state: `unbound` before the first open of the
 * session, `in-step` while each receipt applied, and `diverged` after anything else changed it.
 *
 * @public
 */
export type MirrorState = 'unbound' | 'in-step' | 'diverged';

/** @public */
export interface HostSaveRequest {
  readonly generation: string;
  /** The writer revision that the mirror holds: the host saves that revision. */
  readonly revision: number;
}

/** @public */
export type HostSaveOutcome = 'saved' | 'calculation-required' | 'refused';

/**
 * How a host connects an editor.
 *
 * @public
 */
export interface EditorConnectionOptions {
  /** Sends each message; the host encodes, authorizes and delivers it. */
  readonly transport: ConnectionTransport;
  /** Request a bounded view after each scroll outside the current view. Off by default.
   * When enabled, let the editor manage the view instead of calling setView. */
  readonly followViewport?: boolean;
  /** Timers for retries; the timers of the editor's own window when absent. */
  readonly scheduler?: ConnectionScheduler;
  /** The encoded size of a command; a bounded estimate when absent. */
  readonly sizeOf?: CommandSize;
  /** Saves the workbook on the host. Without it, a connected save is refused. */
  readonly save?: (at: HostSaveRequest) => Promise<HostSaveOutcome>;
}

/**
 * An input that waits for the writer.
 *
 * @public
 */
export interface ConnectedInput {
  readonly inputId: number;
  readonly command: ConnectionCommand;
  readonly state: 'queued' | 'in-flight';
  readonly cancelRequested: boolean;
}

/**
 * An input that left without a change of the mirror: refused, of unknown outcome, cancelled
 * when the mirror diverged, or applied by the writer but not mirrored (`not-mirrored`).
 *
 * @public
 */
export interface ConnectedUnconfirmed {
  readonly inputId: number;
  readonly command: ConnectionCommand;
  readonly reason: string;
}

/** @public */
export interface EditorConnectionState {
  readonly connection: ConnectionStatus;
  readonly mirror: MirrorState;
  /** The writer revision that the local store holds, or null before the first open. */
  readonly mirrorRevision: number | null;
  readonly pending: readonly ConnectedInput[];
  readonly unconfirmed: readonly ConnectedUnconfirmed[];
  /** The last refusal of a connected command, or null. */
  readonly refusal: EditorConnectionCode | null;
  readonly saving: boolean;
  /** Why the session ended, or null while it runs. */
  readonly ended: EditorConnectionCode | null;
}

/** @public */
export type EditorConnectionSave =
  | {
      readonly ok: true;
      readonly outcome: 'saved' | 'calculation-required';
      readonly revision: number;
    }
  | { readonly ok: false; readonly code: EditorConnectionCode; readonly revision: number | null };

/** @public */
export type EditorConnectionResult =
  { readonly ok: true } | { readonly ok: false; readonly code: EditorConnectionCode };

/**
 * A connected editor session.
 *
 * @public
 */
export interface EditorConnection {
  /** One message that the host decoded; anything out of type or bound is dropped. */
  receive(raw: unknown): void;
  channelDown(): void;
  channelUp(): void;
  /** Settle the session again after a refusal that needs it. */
  resync(): void;
  /** Read `range` of `sheet` from the writer, bounded to a viewport. */
  setView(sheet: string, range: ConnectionRange): EditorConnectionResult;
  /** Ask the writer to calculate the revision that it holds. */
  calculate(
    scope?: { kind: 'workbook' } | { kind: 'sheet'; sheet: string }
  ): EditorConnectionResult;
  /** Save on the host through the `save` port. */
  save(): Promise<EditorConnectionSave>;
  /** Cancel an input; an input in flight is only marked. Returns whether it left now. */
  cancel(inputId: number): boolean;
  /** Cancel every input that was not sent. */
  discardQueued(): number;
  state(): EditorConnectionState;
  subscribe(listener: () => void): () => void;
  /** End the session: waiting inputs settle unapplied, the editor is standalone again. */
  disconnect(): void;
}

/** @public */
export type ConnectEditorResult =
  | { readonly ok: true; readonly connection: EditorConnection }
  | { readonly ok: false; readonly code: EditorConnectionCode };

/**
 * The results of the session for paint: the last complete view of the revision that the mirror
 * holds. Never committed to the store. @internal
 */
export interface ConnectedCellResults {
  /** Stable only for this publication. A new session can reuse revision and run numbers. */
  readonly identity?: object;
  readonly sheet: string;
  readonly range: ConnectionRange;
  readonly revision: number;
  readonly runId: number;
  readonly state: CalculationState;
  /** The writer calculated this revision, the view shows that run, and no input waits. */
  readonly current: boolean;
  /** True when every indexed formula on this worksheet has a proven value in this view. */
  readonly complete: boolean;
  /** A returned cell lacks a result. Off-screen cells do not count. */
  readonly unresolved: boolean;
  /** A verified input position. A watch at this revision and run can be outside the view. */
  input?(sheet: string, row: number, col: number, source?: 'view' | 'watch'): boolean;
  cell(sheet: string, row: number, col: number): ConnectionCell | undefined;
  /** The text of a view or watch cell of these results in its number format (`connectedText`). */
  text?(sheet: string, cell: ConnectionCell): string;
}

const SUBMIT_CODES = new Map<string, EditorConnectionCode>([
  ['queue-full', 'queue-full'],
  ['command-too-large', 'command-too-large'],
  ['unauthorized', 'unauthorized'],
]);

const isValueEdit = (op: WorkbookOp): op is Extract<WorkbookOp, { op: ConnectionOp['op'] }> =>
  op.op === 'setCellValue' || op.op === 'clearValues';

/** `refs` as the ops that name them, for the notice of the edits without a confirmed value. */
const namedCells = (sheet: string, refs: readonly string[]) =>
  refs.map((ref) => ({ op: 'setCellValue' as const, sheet, ref }));

const isCount = (n: unknown, max: number): n is number =>
  typeof n === 'number' && Number.isInteger(n) && n >= 0 && n <= max;

class ConnectedSession implements EditRoute, EditorConnection {
  readonly #edits: CellEditing;
  readonly #store: WorkbookDocumentStore;
  readonly #controller: ConnectionController;
  readonly #savePort: EditorConnectionOptions['save'];
  readonly #locale: () => NumberLocale;
  readonly #cells = new ConnectedCells();
  readonly #listeners = new Set<() => void>();
  /** What each waiting command says once the mirror holds it. */
  readonly #applied = new WeakMap<ConnectionCommand, () => void>();
  /** The cells that a clear empties without an op (`alsoClears`), by its ops, then its command. */
  readonly #alsoCleared = new WeakMap<object, readonly string[]>();
  readonly maxOps = MAX_COMMAND_OPS;
  #unconfirmed: ConnectedUnconfirmed[] = [];
  #mirror: MirrorState = 'unbound';
  #mirrorRevision: number | null = null;
  #localRevision: number;
  #applying = false;
  #generation: string | null = null;
  #refusal: EditorConnectionCode | null = null;
  #ended: EditorConnectionCode | null = null;
  #saving = false;
  /** The kept inputs whose cells have no later confirmed value: the status strip names them. */
  readonly #outcomes = new OutcomeBook();
  #notifyPending = false;
  readonly #viewport?: ViewportFollower;
  #results: {
    view: PublishedView;
    identity: object;
    cells: Map<string, ConnectionCell>;
    input: NonNullable<ConnectedCellResults['input']>;
    text: NonNullable<ConnectedCellResults['text']>;
    complete: boolean;
    unresolved: boolean;
    formulaError: boolean;
  } | null = null;

  constructor(
    edits: CellEditing,
    store: WorkbookDocumentStore,
    scheduler: ConnectionScheduler,
    locale: () => NumberLocale,
    options: EditorConnectionOptions
  ) {
    this.#edits = edits;
    this.#store = store;
    this.#localRevision = store.revision;
    this.#savePort = options.save;
    this.#locale = locale;
    if (options.followViewport)
      this.#viewport = new ViewportFollower((sheet, range) => {
        return (
          this.#current() &&
          this.#edits.target?.entry.name === sheet &&
          this.setView(sheet, range).ok
        );
      });
    this.#controller = new ConnectionController({
      transport: options.transport,
      scheduler,
      ...(options.sizeOf ? { sizeOf: options.sizeOf } : {}),
      ports: {
        settled: (s) => editorCommand(this.#edits, () => this.#settled(s)),
        status: (s) => this.#checkMirror(s),
      },
    });
    this.#controller.subscribe(() => this.#changed());
  }

  start(): void {
    this.#controller.connect();
  }

  // ---- The route of the editing commands ---------------------------------------------------

  edit(
    target: EditTarget,
    ops: readonly WorkbookOp[],
    options: TransactOptions,
    applied?: () => void
  ): EditResult | null {
    if (!this.#current() || target.store !== this.#store) return null;
    if (this.#mirror === 'diverged') return this.#refuse('mirror-diverged');
    // Only cell values go to the writer; a command with any other op is refused whole.
    if (ops.length === 0 || !ops.every(isValueEdit)) return this.#refuse('connected-unsupported');
    const command: ConnectionCommand = {
      kind: 'edit',
      ops: ops.map((o): ConnectionOp =>
        o.op === 'clearValues'
          ? { op: o.op, sheet: o.sheet, ref: o.ref }
          : { op: o.op, sheet: o.sheet, ref: o.ref, value: o.value }
      ),
      selectionBefore: options.selectionBefore ?? null,
      selectionAfter: options.selectionAfter ?? null,
    };
    // The words name the selection of the command, so another selection by then says nothing.
    if (applied)
      this.#applied.set(command, () => {
        if (this.#edits.target?.selection === target.selection) applied();
      });
    carryEntries(ops, command.ops);
    const also = this.#alsoCleared.get(ops);
    if (also) this.#alsoCleared.set(command, also);
    return this.#submit(command);
  }

  step(target: EditTarget, step: 'undo' | 'redo'): EditResult | null {
    if (!this.#current() || target.store !== this.#store) return null;
    if (this.#mirror === 'diverged') return this.#refuse('mirror-diverged');
    // The step goes after every waiting command: it is admitted on the history that those
    // commands leave (`projectHistory`), so a waiting redo can be undone, and a waiting edit
    // clears the redo steps before a redo can use them. A refusal sends and changes nothing.
    const after = this.history(target.store)!;
    if ((step === 'undo' ? after.undo : after.redo) === 0)
      return {
        ok: false,
        refusal: { code: step === 'undo' ? 'nothing-to-undo' : 'nothing-to-redo' },
      };
    return this.#submit({ kind: step });
  }

  /**
   * The undo and redo steps once the waiting commands land, in order, from the mirror's history
   * now. The snapshot shows Undo and Redo by it, and `step` admits by it, so the two agree. A
   * cancelled command in flight can still land or not: a step counts only when both hold.
   * Undefined for another store, or after the session ended: the store's own history holds.
   */
  history(store: WorkbookDocumentStore): ProjectedHistory | undefined {
    if (!this.#current() || store !== this.#store) return undefined;
    const waiting = this.#controller.pending().map((p) => ({
      kind: p.command.kind,
      uncertain: p.cancelRequested,
    }));
    return projectHistory(historyDepth(this.#store), waiting);
  }

  savesInHost(): boolean {
    return this.#current();
  }

  /** Whether an input waits for its receipt: formula values can be out of date. */
  waiting(): boolean {
    return this.#current() && this.#controller.status().pending > 0;
  }

  /** An entry counts also when a later command clears it: that command can still be refused. */
  waitingWrites(sheet: string): WaitingWrites | null {
    if (!this.waiting()) return null;
    const cells: GridPoint[] = [];
    let steps = false;
    for (const { command } of this.#controller.pending()) {
      if (command.kind !== 'edit') {
        steps = true;
        continue;
      }
      for (const op of command.ops) {
        if (op.op !== 'setCellValue' || op.sheet !== sheet || op.value.type === 'empty') continue;
        const at = parseCellRef(op.ref);
        if (at) cells.push(at);
      }
    }
    return { cells, steps };
  }

  noticed(sheet: string): readonly GridPoint[] {
    return this.#current() ? this.#outcomes.cells(sheet) : [];
  }

  alsoClears(ops: readonly WorkbookOp[], refs: readonly string[]): void {
    this.#alsoCleared.set(ops, refs);
  }

  takesStepNow(): boolean {
    if (!this.#current() || this.#mirror !== 'in-step') return false;
    const { phase, pending } = this.#controller.status();
    return phase === 'online' && pending === 0;
  }

  changes(target: EditTarget): CellChanges | null {
    if (!this.waiting() || target.store !== this.#store) return null;
    const waiting = this.#controller.pending().map(({ command }) => command);
    const { name, partName } = target.entry;
    const changed = this.#cells.changes(waiting, name, xmlPartOf(target.pkg, partName));
    if (!changed) return null;
    // The store refuses each edit that would change a locked cell (`x:protection/@locked`,
    // `CT_CellProtection`, ECMA-376 Part 1, 18.8.33), and no connected edit unlocks one.
    const refusal = protectionChecks();
    const value = { type: 'empty' } as const;
    return (row, col) =>
      changed(row, col) &&
      !refusal(target.pkg, {
        op: 'setCellValue',
        sheet: name,
        ref: formatCellRef({ row, col }),
        value,
      });
  }

  useStoredValues(): boolean {
    return this.#mirror !== 'diverged' && this.#controller.status().calculation === 'stored';
  }

  /** A finished run does not establish that the active sheet has current results. */
  notice(sheet: string, hasFormulas: boolean): ConnectionNotice | undefined {
    const status = this.#controller.status();
    if (status.phase === 'unauthorized') return 'unauthorized';
    if (
      this.#mirror === 'diverged' ||
      status.phase === 'failed' ||
      status.phase === 'resync-required'
    )
      return 'retry';
    if (status.phase === 'offline') return 'offline';
    if (status.pending > 0) return 'waiting';
    if (status.phase !== 'online' || !hasFormulas) return undefined;
    switch (status.calculation) {
      case 'stored':
        return undefined;
      case 'stale':
        return 'stale';
      case 'queued':
      case 'calculating':
        return 'calculating';
      case 'cancelled':
        return 'cancelled';
      case 'unsupported':
        return 'incomplete';
      case 'failed':
        return 'failed';
      case 'current': {
        if (status.view === 'failed') return 'incomplete';
        if (status.view === 'none') return 'unconfirmed';
        const result = this.results();
        if (!result?.current) return 'receiving';
        if (result.sheet !== sheet) return 'unconfirmed';
        if (this.#results?.formulaError) return 'error';
        if (result.unresolved) return 'incomplete';
        return result.complete ? 'current' : 'visible';
      }
    }
  }

  /** A waiting edit, a receipt for other cells or a calculation never hides an outcome. */
  outcomes(): EditOutcomes {
    // An equal value is confirmed only in a copy that is the revision of the writer.
    const { phase, revision } = this.#controller.status();
    if (
      this.#outcomes.unsettled &&
      phase === 'online' &&
      this.#mirror === 'in-step' &&
      revision === this.#mirrorRevision &&
      this.#store.revision === this.#localRevision
    )
      this.#outcomes.settle(confirmedCells(this.#store.package));
    return this.#outcomes.outcomes();
  }

  /** The user chose the confirmed values over refused ones: these cells need no other receipt. */
  keepsValues(sheet: string, refs: readonly string[]): void {
    // Without a connection, the writer can still hold another value.
    const online = this.#controller.status().phase === 'online';
    if (this.#ended || this.#mirror !== 'in-step' || !online) return;
    const before = this.outcomes();
    this.#outcomes.confirm(Infinity, { kind: 'edit', ops: namedCells(sheet, refs) });
    // Nothing else changed: the editor publishes for this alone.
    const { refused, unknown } = this.outcomes();
    if (refused !== before.refused || unknown !== before.unknown) this.#changed();
  }

  results(): ConnectedCellResults | null {
    if (!this.#current() || this.#mirror !== 'in-step') return null;
    const view = this.#controller.view();
    // Only a view of the revision that the mirror holds: an older or newer one is not its result.
    if (!view || view.revision !== this.#mirrorRevision) return null;
    if (this.#results?.view !== view) {
      const cells = new Map<string, ConnectionCell>();
      for (const c of view.cells) cells.set(`${c.row}:${c.col}`, c);
      // Count distinct proven formula cells once per bounded view. A partial
      // page must not clear the sheet's stale notice for cells outside it.
      const target = this.#edits.target;
      const entry = target?.index.sheets.find((s) => s.name === view.sheet);
      const part = target && entry ? xmlPartOf(target.pkg, entry.partName) : undefined;
      const unresolved = view.cells.some((c) => c.state === 'stale' || c.state === 'error');
      this.#results = {
        view,
        identity: {},
        cells,
        unresolved,
        formulaError: view.cells.some((c) => c.state === 'current' && c.valueKind === 'error'),
        complete: !unresolved && !!part && coversFormulas(part, cells),
        input: (sheet, row, col, source) =>
          sheet === view.sheet &&
          (source === 'watch'
            ? row >= 0 && row < 1048576 && col >= 0 && col < 16384
            : row >= view.range.top &&
              row <= view.range.bottom &&
              col >= view.range.left &&
              col <= view.range.right) &&
          confirmedInput(part, row, col),
        text: (name, cell) => {
          // Read the workbook at the call, and only while the editor still holds this store.
          const now = this.#edits.target;
          const shown = now?.index.sheets.find((s) => s.name === name);
          return now && shown && now.store === this.#store
            ? connectedText({ ...now, entry: shown }, cell, this.#locale())
            : cell.text;
        },
      };
    }
    const { cells } = this.#results;
    const status = this.#controller.status();
    const current =
      status.phase === 'online' &&
      status.calculation === 'current' &&
      status.view === 'current' &&
      status.pending === 0 &&
      status.revision === view.revision;
    return {
      sheet: view.sheet,
      range: view.range,
      revision: view.revision,
      runId: view.runId,
      state: status.calculation,
      current,
      identity: this.#results.identity,
      complete: current && this.#results.complete,
      unresolved: this.#results.unresolved,
      input: this.#results.input,
      text: this.#results.text,
      cell: (sheet, row, col) => (sheet === view.sheet ? cells.get(`${row}:${col}`) : undefined),
    };
  }

  // ---- The host's calls -----------------------------------------------------------------------

  receive(raw: unknown): void {
    if (this.#current()) this.#controller.receive(raw);
  }

  channelDown(): void {
    if (this.#current()) this.#controller.channelDown();
  }

  channelUp(): void {
    if (this.#current()) this.#controller.channelUp();
  }

  resync(): void {
    if (this.#current()) this.#controller.resync();
  }

  viewport(sheet: string, panes: VisiblePanes) {
    this.#viewport?.paint(sheet, panes, this.#edits.target?.selection.active);
  }

  setView(sheet: string, range: ConnectionRange): EditorConnectionResult {
    if (!this.#current()) return { ok: false, code: this.#ended ?? 'disconnected' };
    const known = this.#edits.target?.index.sheets.some((s) => s.name === sheet) ?? false;
    const r = range as Partial<ConnectionRange> | null;
    const valid =
      known &&
      isCount(r?.top, MAX_GRID_ROW) &&
      isCount(r?.bottom, MAX_GRID_ROW) &&
      isCount(r?.left, MAX_GRID_COL) &&
      isCount(r?.right, MAX_GRID_COL) &&
      r.top! <= r.bottom! &&
      r.left! <= r.right! &&
      (r.bottom! - r.top! + 1) * (r.right! - r.left! + 1) <= MAX_VIEW_CELLS;
    if (!valid) return { ok: false, code: 'bad-view' };
    const { top, left, bottom, right } = range;
    this.#controller.setView(sheet, { top, left, bottom, right });
    return { ok: true };
  }

  calculate(
    scope: { kind: 'workbook' } | { kind: 'sheet'; sheet: string } = { kind: 'workbook' }
  ): EditorConnectionResult {
    if (!this.#current()) return { ok: false, code: this.#ended ?? 'disconnected' };
    if (this.#mirror === 'diverged') return { ok: false, code: 'mirror-diverged' };
    if (this.#edits.changed || this.#edits.composing) return { ok: false, code: 'pending-input' };
    const r = this.#controller.calculate(scope);
    return r.ok ? r : { ok: false, code: r.code === 'disposed' ? 'disconnected' : r.code };
  }

  #sameRevision(at: HostSaveRequest): boolean {
    const status = this.#controller.status();
    return (
      this.#current() &&
      !this.#applying &&
      this.#mirror === 'in-step' &&
      this.#generation === at.generation &&
      status.generation === at.generation &&
      this.#mirrorRevision === at.revision &&
      status.revision === at.revision &&
      status.phase === 'online' &&
      status.pending === 0 &&
      !this.#edits.changed &&
      !this.#edits.composing
    );
  }

  async save(): Promise<EditorConnectionSave> {
    const refused = (code: EditorConnectionCode, revision: number | null = null) =>
      ({ ok: false, code, revision }) as const;
    if (!this.#current()) return refused(this.#ended ?? 'disconnected');
    const port = this.#savePort;
    if (!port) return refused('save-unavailable');
    if (this.#saving) return refused('save-running');
    if (this.#mirror !== 'in-step') return refused('mirror-diverged');
    const status = this.#controller.status();
    if (status.phase !== 'online') return refused('offline');
    // A waiting input is not in the revision that the host would save: it stays, and the user
    // saves after its receipt.
    if (status.pending > 0 || this.#edits.changed || this.#edits.composing)
      return refused('pending-input');
    if (
      status.revision !== this.#mirrorRevision ||
      status.generation !== this.#generation ||
      this.#applying
    )
      return refused('mirror-diverged');
    const at: HostSaveRequest = Object.freeze({
      generation: this.#generation!,
      revision: this.#mirrorRevision!,
    });
    this.#saving = true;
    this.#changed();
    let outcome: unknown;
    try {
      // A listener of the saving state can change the workbook or the input.
      outcome = this.#sameRevision(at) ? await port(at) : null;
    } catch {
      outcome = null;
    } finally {
      this.#saving = false;
    }
    // The editor, the session or the mirror can have moved while the host saved.
    this.#changed();
    if (!this.#sameRevision(at)) return refused('not-current', at.revision);
    if (outcome === 'saved' || outcome === 'calculation-required')
      return { ok: true, outcome, revision: at.revision };
    return refused(outcome === 'refused' ? 'save-refused' : 'save-failed', at.revision);
  }

  cancel(inputId: number): boolean {
    if (this.#ended) return false;
    const kept = this.#unconfirmed.length;
    this.#unconfirmed = this.#unconfirmed.filter((u) => u.inputId !== inputId);
    this.#outcomes.remove(inputId);
    const left = this.#controller.cancel(inputId);
    if (kept !== this.#unconfirmed.length) this.#changed();
    return left || kept !== this.#unconfirmed.length;
  }

  discardQueued(): number {
    return this.#ended ? 0 : this.#controller.discardQueued();
  }

  state(): EditorConnectionState {
    this.#current();
    return {
      connection: this.#controller.status(),
      mirror: this.#mirror,
      mirrorRevision: this.#mirrorRevision,
      pending: this.#controller.pending().map((p) => ({
        inputId: p.inputId,
        command: p.command,
        state: p.state,
        cancelRequested: p.cancelRequested,
      })),
      unconfirmed: [...this.#unconfirmed],
      refusal: this.#refusal,
      saving: this.#saving,
      ended: this.#ended,
    };
  }

  subscribe(listener: () => void): () => void {
    if (this.#ended) return () => {};
    this.#listeners.add(listener);
    return () => this.#listeners.delete(listener);
  }

  workbookClosed(): void {
    this.#end('document-replaced');
  }

  disconnect(): void {
    this.#end('disconnected');
  }

  // ---- Steps ----------------------------------------------------------------------------------

  /** Whether the session still holds the workbook that it connected; ends it when not. */
  #current(): boolean {
    if (this.#ended) return false;
    // A pick temporarily disables editing. The editor removes this route
    // through workbookClosed only when it releases the open workbook.
    if (this.#edits.route !== this) {
      this.#end('document-replaced');
      return false;
    }
    if (!this.#applying && this.#store.revision !== this.#localRevision) this.#diverge();
    return true;
  }

  #end(code: EditorConnectionCode): void {
    if (this.#ended) return;
    this.#ended = code;
    if (this.#edits.route === this) this.#edits.route = null;
    this.#results = null;
    // Disposal can begin inside a send. Notify the end only after the
    // controller has settled every remaining input, in #checkMirror.
    this.#controller.dispose();
  }

  #refuse(code: EditorConnectionCode): EditResult {
    this.#refusal = code;
    this.#changed();
    return { ok: false, refusal: { code: 'not-editable', detail: code } };
  }

  #submit(command: ConnectionCommand): EditResult {
    // A host that answers inside `send` settles the input before `submit` returns: the
    // settlement carries the command, so nothing here waits for the input id.
    const r = this.#controller.submit(command);
    if (!r.ok) return this.#refuse(SUBMIT_CODES.get(r.code) ?? 'disconnected');
    this.#refusal = null;
    this.#changed();
    return { ok: true };
  }

  /** The first open binds the mirror: the writer must hold the workbook as it opened. */
  #bind(status: ConnectionStatus): void {
    if (this.#mirror !== 'unbound' || status.generation === null) return;
    this.#generation = status.generation;
    this.#mirror = 'in-step';
    this.#mirrorRevision = OPEN_REVISION;
  }

  #checkMirror(status: ConnectionStatus): void {
    if (this.#ended) {
      if (status.phase === 'disposed') {
        if (this.#ended === 'disconnected') this.#edits.refresh();
        const final = [...this.#listeners];
        this.#listeners.clear();
        afterListeners(this.#edits, () => runListeners(final));
      }
      return;
    }
    if (status.phase === 'unauthorized') this.#results = null;
    this.#bind(status);
    if (
      this.#mirror === 'in-step' &&
      (status.generation !== this.#generation ||
        status.revision !== this.#mirrorRevision ||
        this.#store.revision !== this.#localRevision)
    )
      this.#diverge();
  }

  #diverge(): void {
    if (this.#mirror === 'diverged') return;
    this.#mirror = 'diverged';
    this.#refusal = 'mirror-diverged';
    this.#results = null;
    // Inputs not yet sent stay with the user, unsent: the mirror can no longer show them.
    for (const p of this.#controller.pending())
      if (p.state === 'queued') this.#keep(p.inputId, p.command, 'mirror-diverged');
    this.#controller.discardQueued();
  }

  #settled(s: InputSettlement): void {
    const command = s.command;
    // An input that the user cancelled leaves, as one that the divergence kept already; any other
    // that did not apply stays for the user.
    if (s.outcome === 'cancelled') return;
    if (s.outcome === 'disposed' || s.outcome === 'kept')
      return this.#keep(s.inputId, command, s.reason ?? this.#ended ?? 'disconnected');
    if (this.#ended || !this.#current()) return;
    this.#bind(this.#controller.status());
    if (this.#mirror !== 'in-step' || s.baseRevision !== this.#mirrorRevision) {
      this.#diverge();
      if (s.outcome === 'confirmed') this.#keep(s.inputId, command, 'not-mirrored');
      return;
    }
    if (s.outcome === 'no-op') {
      // The cells hold the values of this input already.
      this.#confirmed(s.inputId, command);
      if (command.kind === 'edit') noteUnchanged(this.#edits, this.#store, command.ops);
      return;
    }
    // Publish the editor change only after both revisions describe the
    // accepted transaction. A change listener may immediately request a save.
    this.#applying = true;
    try {
      if (!this.#apply(command) || this.#store.revision !== this.#localRevision + 1) {
        this.#diverge();
        return this.#keep(s.inputId, command, 'not-mirrored');
      }
      this.#localRevision = this.#store.revision;
      this.#mirrorRevision = s.revision;
      this.#cells.applied(command, historyDepth(this.#store));
      this.#confirmed(s.inputId, command);
      // The pasted cells are in the mirror only now. A refused or cancelled paste never gets here.
      if (command.kind === 'edit')
        noteCarriedPaste(this.#edits, this.#store, command.selectionAfter);
    } finally {
      this.#applying = false;
    }
    this.#applied.get(command)?.();
  }

  /** The writer confirmed `command`, also for the empty cells that a clear sent no op for. */
  #confirmed(inputId: number, command: ConnectionCommand): void {
    this.#outcomes.confirm(inputId, command);
    const refs = this.#alsoCleared.get(command);
    if (!refs || command.kind !== 'edit') return;
    this.#outcomes.confirm(inputId, { kind: 'edit', ops: namedCells(command.ops[0]!.sheet, refs) });
  }

  /**
   * Apply a command with a verified receipt to the mirror, with the history entry that the
   * standalone editor gives it (`CellEditing.#transact`): the label of its first op, its sheet,
   * and the selections that it carries.
   */
  #apply(command: ConnectionCommand): boolean {
    const store = this.#store;
    if (command.kind === 'edit') {
      const { ops, selectionBefore, selectionAfter } = command;
      const options: TransactOptions = {
        label: ops[0]!.op,
        baseRevision: store.revision,
        sheet: selectionBefore?.sheet ?? ops[0]!.sheet,
        ...(selectionBefore ? { selectionBefore } : {}),
        ...(selectionAfter ? { selectionAfter } : {}),
      };
      return transactEntries(this.#edits, store, ops, options).ok;
    }
    if (!(command.kind === 'undo' ? store.canUndo : store.canRedo)) return false;
    return this.#edits.replayStep(store, command.kind).ok;
  }

  #keep(inputId: number, command: ConnectionCommand, reason: string): void {
    this.#unconfirmed.push({ inputId, command, reason });
    this.#outcomes.keep(inputId, command, reason, confirmedCells(this.#store.package));
    if (this.#unconfirmed.length > MAX_UNCONFIRMED_INPUTS)
      this.#outcomes.remove(this.#unconfirmed.shift()!.inputId);
  }

  #changed(): void {
    if (this.#ended || this.#edits.route !== this) return;
    this.#edits.refresh();
    // A listener can start another edit. Finish the current command (including
    // closing its draft) before any observer can open the next one.
    if (this.#notifyPending || this.#ended) return;
    this.#notifyPending = true;
    afterListeners(this.#edits, () => {
      this.#notifyPending = false;
      // Disconnect delivers a separate final notice. Stop this round if a listener ends it.
      for (const listener of [...this.#listeners]) {
        if (this.#ended) break;
        try {
          listener();
        } catch (error) {
          reportListenerError(error);
        }
      }
    });
  }
}

/**
 * Connect `editor` to a host's writer session. The editor must show the workbook as it opened:
 * no edit and no history, and the host opened the same file on the writer. From then on, cell
 * values that the grid and the formula bar commit, and undo and redo, go to the transport;
 * the editor applies each one after its receipt. Every other edit is refused while connected.
 *
 * @public
 */
export function connectEditor(
  editor: XlsxEditorInstance,
  options: EditorConnectionOptions
): ConnectEditorResult {
  if (typeof options?.transport?.send !== 'function') return { ok: false, code: 'bad-options' };
  const edits = editingOf(editor);
  const target = edits?.target;
  if (!edits || !target) return { ok: false, code: 'not-ready' };
  // A session that no longer holds its workbook ends here, so a new one can start.
  if (edits.route instanceof ConnectedSession) edits.route.state();
  if (edits.route) return { ok: false, code: 'already-connected' };
  const { store } = target;
  if (store.revision !== 0 || store.canUndo || store.canRedo)
    return { ok: false, code: 'not-initial' };
  const timers = hostTimers(() => editorHostElement(editor));
  const scheduler: ConnectionScheduler = options.scheduler ?? {
    setTimeout: (run, ms) => timers.setTimeout(run, ms),
    clearTimeout: (handle) => timers.clearTimeout(handle as number),
  };
  const session = new ConnectedSession(
    edits,
    store,
    scheduler,
    () => editor.snapshot().numberLocale,
    options
  );
  edits.route = session;
  session.start();
  return { ok: true, connection: session };
}

/** The results hook of `editor`'s session for paint, or null. @internal */
export function connectedResultsOf(editor: object): ConnectedCellResults | null {
  return editingOf(editor)?.route?.results() ?? null;
}
