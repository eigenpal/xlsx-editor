// The file session of an editor: open a file after its inventory, start a blank workbook or a
// workbook from a template, save to a destination that the host owns with a conflict check, keep
// recovery copies, restore one only when the user chooses it, and autosave when the host turns it
// on. The rules are those of `store/file/save-session.ts`; this module binds them to an editor.
//
// Binding rules, so that the bytes of one document never go to the destination of another:
// - A save session is bound to one document store: the store that the editor holds after the
//   session's own open. Its bytes come from that store alone, never from whatever the editor
//   shows at the save, and only while the editor still shows that store (`document-changed`).
// - While an open of the session runs, every save and every automatic write is refused with
//   `file-opening`, before any load callback can run. A host that saves from a `change` event
//   of the load gets that refusal, never a write.
// - Each open has a token. Only the latest open of the session can bind, and only the store that
//   its own load committed (`LoadRequest`), never a store found by the identity of the bytes. A
//   load that fails keeps the workbook that was open, also when it was read from the same array,
//   and the open gives a refusal. A load by another caller that settles during the open leaves
//   the session unbound (`open-ambiguous`). A failed open keeps the binding of the document that
//   stays open.
// - A load or a close by another caller ends the binding (`detached`).
// - A new document (blank, from a template, or a restored copy) is fresh: its first save needs a
//   destination that holds no bytes, and an overwrite is refused until that save.
// - Each save writes the revision of its call, and an overwrite replaces only the version that a
//   conflict of the document reported (`store/file/save-session.ts`).
// - A save never commits an open cell edit or clears a shown message: a save with an open edit is
//   refused with `edit-open`, and the edit, its text, and the history stay. An open, a new
//   document, or a restore never drops an open cell edit either: it is refused with `edit-open`.
// - `close()` fences an open that still runs: it binds nothing and gives `session-closed`. The
//   editor load that the open started still settles, because the editor has no load cancel.
// - Each request that loads takes its ticket at the call, before any wait: the token, the shown
//   store, its revision, its cell edit, and the editor status. The load starts only while the
//   ticket still holds, so a recovery copy that reads slowly never replaces a later open, a load
//   by another caller, a later edit, or a changed cell edit (`open-superseded`, `document-changed`).
// - An open and a restore copy the exact view of their input at the call, before any wait
//   (`ownedBytes`): a host that reads its next file into the same array changes nothing.

import {
  blankWorkbook,
  createWorkbookSaveSession,
  inspectWorkbookFile,
  inspectWorkbookPackage,
  saveXlsxSteps,
  workbookFromTemplate,
  type RecoveryCopy,
  type RecoveryPolicy,
  type TemplateReset,
  type WorkbookDestination,
  type WorkbookDocumentStore,
  type WorkbookFileInventory,
  type WorkbookFileRefusalCode,
  type WorkbookSaveOptions,
  type WorkbookSaveResult,
  type WorkbookSaveSession,
  type WorkbookSaveState,
  type WorkbookSaveWork,
} from '../store/index.ts';
import { copySavePolicy, destinationOf } from '../store/file/save-policy.ts';
import { handOver, ownedBytes } from '../store/file/owned-bytes.ts';
import { editingOf } from './cell-editing.ts';
import { editorTextOf } from './editor-text.ts';
import type { EditorSnapshot } from './editor-model.ts';
import { pickedLoadOf, type LoadRequest } from './load-steps.ts';
import { hostElementOfEditor, hostTimers } from './host-realm.ts';
import { runStepsInSlices } from './sliced-steps.ts';
import type { XlsxEditorInstance } from './xlsx-editor.ts';

/**
 * The options of a file session.
 *
 * @public
 */
export interface WorkbookFileSessionOptions {
  /**
   * Names the recovery copies of the session. Give each tab or window its own id when the
   * recovery store outlives the page. `workbook` by default.
   */
  readonly id?: string;
  /** Keep recovery copies: off unless the host sets it. */
  readonly recovery?: RecoveryPolicy;
  /**
   * Autosave: off unless the host sets it. It needs `recovery`. `recovery` writes recovery copies
   * only; `destination` saves to the destination too. `schedule` defaults to the timers of the
   * editor's window.
   */
  readonly autosave?: {
    readonly mode: 'recovery' | 'destination';
    readonly delayMs: number;
    readonly schedule?: (run: () => void, delayMs: number) => () => void;
  };
}

/**
 * Where a new document saves. Its first save needs a destination that holds no bytes, so a
 * template or another file is never replaced by the new document. Without a destination, only
 * `saveCopy` writes.
 *
 * @public
 */
export interface WorkbookNewTarget {
  readonly destination?: WorkbookDestination;
}

/**
 * Where an opened workbook saves: a destination, and the version that it holds now. Without a
 * destination, only `saveCopy` writes.
 *
 * @public
 */
export interface WorkbookOpenTarget extends WorkbookNewTarget {
  /**
   * The destination version of the opened bytes. Omitted or null, the destination must hold no
   * bytes at the first save.
   */
  readonly version?: string | null;
}

/**
 * Why an open changed nothing.
 *
 * - The codes of `inspectWorkbookFile` for a file that the engine does not open.
 * - The codes of `blankWorkbook` and `workbookFromTemplate` for a new workbook.
 * - `open-failed`: the editor did not open the workbook, such as when the fonts do not load.
 * - `open-superseded`: a later open, of the session or of another caller, replaced this one
 *   before it settled.
 * - `open-ambiguous`: another load settled during the open, so the session cannot tell which
 *   document the editor shows. The session binds none: open the file again.
 * - `document-changed`: the shown workbook, its revision, or its cell edit changed after the call
 *   and before the load started, such as during the read of a recovery copy. Nothing loads.
 * - `file-opening`: a recovery copy cannot restore while another open or load runs.
 * - `edit-open`: a cell edit is open. An open never drops it: commit or cancel it, then open.
 * - `bad-destination`: the target destination has no `version` and `write` functions, or the
 *   version is not text.
 * - `no-recovery-copy`: the recovery store has no copy with the id.
 * - `session-closed`: the session was closed.
 *
 * @public
 */
export type WorkbookFileOpenResult =
  | {
      readonly ok: true;
      readonly inventory: WorkbookFileInventory;
      readonly snapshot: EditorSnapshot;
    }
  | {
      readonly ok: false;
      readonly code:
        | WorkbookFileRefusalCode
        | 'open-failed'
        | 'open-superseded'
        | 'open-ambiguous'
        | 'document-changed'
        | 'file-opening'
        | 'edit-open'
        | 'bad-destination'
        | 'no-recovery-copy'
        | 'session-closed'
        | (string & {});
      readonly detail?: string;
    };

/**
 * The state of a file session.
 *
 * @public
 */
export interface WorkbookFileSessionState {
  /** The inventory of the open workbook, or null when the session opened none. */
  readonly inventory: WorkbookFileInventory | null;
  /** The save state of the open workbook, or null when the session opened none. */
  readonly save: WorkbookSaveState | null;
  /** True when another caller opened or closed the workbook of the session. */
  readonly detached: boolean;
}

/**
 * The file session of one editor.
 *
 * @public
 */
export interface WorkbookFileSession {
  /** Inspect `bytes` and open them. A file that does not open leaves the open workbook as it is. */
  open(
    bytes: Uint8Array | ArrayBuffer,
    target?: WorkbookOpenTarget
  ): Promise<WorkbookFileOpenResult>;
  /** Open a blank workbook with one sheet. Its name is the editor's new sheet name by default. */
  openBlank(
    target?: WorkbookNewTarget & { readonly sheetName?: string }
  ): Promise<WorkbookFileOpenResult>;
  /**
   * Open a new workbook from a template, with the values of `resets` cleared. The new workbook
   * is fresh: it never saves over the template or any other bytes.
   */
  openFromTemplate(
    template: Uint8Array | ArrayBuffer,
    resets?: readonly TemplateReset[],
    target?: WorkbookNewTarget
  ): Promise<WorkbookFileOpenResult>;
  /**
   * The recovery copies of the store, oldest first. Empty without a recovery store, and when the
   * store fails to list them.
   */
  recoveries(): Promise<readonly RecoveryCopy[]>;
  /**
   * Open a recovery copy. Call it only after the user chose the copy. With `version`, it saves
   * over the destination that holds that version; without it, the destination must be empty.
   * The copy loads only if nothing changed since the call: a later open or load, a close, an
   * edit, or a change of the cell edit refuses it, and the workbook on screen stays.
   */
  restoreRecovery(copy: RecoveryCopy, target?: WorkbookOpenTarget): Promise<WorkbookFileOpenResult>;
  /** Remove a recovery copy. False if the copy is missing, replaced, or unavailable. */
  discardRecovery(copy: RecoveryCopy): Promise<boolean>;
  /**
   * Save the revision at the call to the destination of the document. Refused with `edit-open`
   * while a cell edit is open, and with `file-opening` while an open runs. `overwrite` replaces
   * only the exact version that a conflict of this document reported (`WorkbookSaveOptions`).
   */
  save(options?: WorkbookSaveOptions): Promise<WorkbookSaveResult>;
  /** Save to `destination`, which must hold no bytes. The session keeps its destination. */
  saveCopy(destination: WorkbookDestination): Promise<WorkbookSaveResult>;
  /** Turn a paused autosave on again. */
  resumeAutosave(): void;
  state(): WorkbookFileSessionState;
  /** The work of the save session of the open workbook, or null. */
  work(): WorkbookSaveWork | null;
  /** Called after each state change. Returns the unsubscribe function. */
  subscribe(listener: () => void): () => void;
  /** Stop the session. The editor and its workbook stay. */
  close(): void;
}

const closedResult: WorkbookSaveResult = { ok: false, code: 'session-closed' };
const openingResult: WorkbookSaveResult = { ok: false, code: 'file-opening' };
const editOpenResult: WorkbookSaveResult = { ok: false, code: 'edit-open' };

/** The save session of one document: the store it reads, and its inventory. */
interface Binding {
  readonly store: WorkbookDocumentStore;
  readonly inventory: WorkbookFileInventory;
  readonly saves: WorkbookSaveSession;
  readonly off: () => void;
}

/** How a load names its destination: an opened file, a new document, or a restored copy. */
type LoadKind = 'opened' | 'new' | 'restored';

/** What a request to load saw at its call. A change of any of it makes the request stale. */
interface Ticket {
  readonly token: number;
  readonly store: WorkbookDocumentStore | null;
  readonly revision: number | null;
  readonly status: EditorSnapshot['status'];
  readonly editing: boolean;
  readonly editText: string | null;
}

/**
 * Start the file session of `editor`. Throws a `TypeError` on a bad recovery or autosave policy,
 * before the session changes anything. Every other method gives a typed result: a host store,
 * destination, or callback that throws never rejects a promise of the session.
 *
 * @public
 */
export function createWorkbookFileSession(
  editor: XlsxEditorInstance,
  options: WorkbookFileSessionOptions = {}
): WorkbookFileSession {
  const timers = hostTimers(() => hostElementOfEditor(editor));
  // The options are copied and checked once, here: a bad policy throws before any open, and a
  // later change of the host's objects changes nothing.
  const id = options.id ?? 'workbook';
  if (typeof id !== 'string' || id.length === 0) throw new TypeError('a file session id is text');
  const hostAutosave = options.autosave;
  const { recovery, autosave } = copySavePolicy(
    options.recovery,
    hostAutosave
      ? {
          mode: hostAutosave.mode,
          delayMs: hostAutosave.delayMs,
          schedule:
            hostAutosave.schedule ??
            ((run: () => void, ms: number) => {
              const handle = timers.setTimeout(run, ms);
              return () => timers.clearTimeout(handle);
            }),
        }
      : undefined
  );
  const listeners = new Set<() => void>();
  let binding: Binding | null = null;
  let detached = false;
  let closed = false;
  let opens = 0;
  /** The token of the latest open of the session. */
  let latest = 0;
  /** Opens of the session that run now. Every save is refused while one runs. */
  let opening = 0;
  let state: WorkbookFileSessionState = { inventory: null, save: null, detached: false };

  const publish = () => {
    state = {
      inventory: binding?.inventory ?? null,
      save: binding?.saves.state() ?? null,
      detached,
    };
    for (const l of [...listeners])
      try {
        l();
      } catch {
        // A listener that throws does not stop the others.
      }
  };

  /** The store that the editor shows now, or null. */
  const shownStore = () => editingOf(editor)?.target?.store ?? null;

  /** Take the ticket of a request to load, at its call. A later request makes it stale. */
  const reserve = (): Ticket => {
    const store = shownStore();
    const s = editor.snapshot();
    return {
      token: ++latest,
      store,
      revision: store?.revision ?? null,
      status: s.status,
      editing: s.editing,
      editText: s.editText,
    };
  };

  /**
   * Why a request to load is refused at its call, before it takes a ticket: a refused request
   * never makes an earlier one stale. An open never drops an open cell edit.
   */
  const refuseLoad = (): WorkbookFileOpenResult | null => {
    if (closed) return { ok: false, code: 'session-closed' };
    if (editor.snapshot().editing) return { ok: false, code: 'edit-open' };
    return null;
  };

  /** Why `ticket` no longer allows its load to start, or null when it still holds. */
  const staleTicket = (ticket: Ticket): WorkbookFileOpenResult | null => {
    if (closed) return { ok: false, code: 'session-closed' };
    if (ticket.token !== latest) return { ok: false, code: 'open-superseded' };
    const store = shownStore();
    const s = editor.snapshot();
    const same =
      store === ticket.store &&
      (store?.revision ?? null) === ticket.revision &&
      s.status === ticket.status &&
      s.editing === ticket.editing &&
      s.editText === ticket.editText;
    return same ? null : { ok: false, code: 'document-changed' };
  };

  const unbind = () => {
    const old = binding;
    binding = null;
    if (!old) return;
    old.off();
    old.saves.close();
  };

  const offLoad = editor.on('change', (change) => {
    // The session's own open decides its binding when it settles.
    if (!change.source || opening > 0 || !binding) return;
    if (shownStore() === binding.store) return;
    // Another caller opened or closed a workbook: the binding no longer describes it.
    unbind();
    detached = true;
    publish();
  });

  function bind(
    store: WorkbookDocumentStore,
    found: WorkbookFileInventory,
    target: WorkbookOpenTarget,
    kind: LoadKind
  ): void {
    unbind();
    opens += 1;
    detached = false;
    const fresh = kind === 'new' || (kind === 'restored' && target.version == null);
    const shows = () => binding?.store === store && shownStore() === store && !closed;
    const saves = createWorkbookSaveSession({
      id: `${id}.${opens}`,
      source: {
        revision: () => store.revision,
        bytes: async (_automatic, capture) => {
          if (closed) return { refused: 'document-changed' };
          if (opening > 0) return { refused: 'file-opening' };
          if (!shows()) return { refused: 'document-changed' };
          const snapshot = editor.snapshot();
          if (snapshot.status !== 'ready') return { refused: 'not-ready' };
          // A save never commits a draft: the edit, its text, and the history stay.
          if (snapshot.editing) return { refused: 'edit-open' };
          const revision = store.revision;
          // Capture the same save copy as editor.save(), also for recovery. A changed
          // source can require x:pivotCacheDefinition/@invalid on that copy only
          // (CT_PivotCacheDefinition, ECMA-376 Part 1, 18.10.1.67).
          const bytes = await runStepsInSlices(
            saveXlsxSteps(store.saveCopy()),
            hostElementOfEditor(editor)
          );
          // Made for this save and given away: the session takes it without another copy. A
          // deferred result gives its bytes through `capture`.
          capture(handOver(bytes));
          return { revision };
        },
        busy: () => {
          const s = editor.snapshot();
          return opening > 0 || !shows() || s.status !== 'ready' || s.editing;
        },
        // The store's own changes: another document's edits never reach this session.
        subscribe: (listener) => store.subscribe(() => listener()),
      },
      ...(target.destination ? { destination: target.destination } : {}),
      version: target.version ?? null,
      // Opened bytes with their version are saved; with no version, the destination is empty.
      savedRevision: kind === 'opened' && target.destination && target.version != null ? 0 : null,
      fresh: fresh || (target.destination !== undefined && target.version == null),
      // A store starts at revision 0: an edit from a load listener is already unsaved.
      baseRevision: 0,
      ...(recovery ? { recovery } : {}),
      ...(autosave ? { autosave } : {}),
      saveRefusal: found.saveRefusal,
    });
    binding = { store, inventory: found, saves, off: saves.subscribe(publish) };
  }

  async function load(
    bytes: Uint8Array,
    target: WorkbookOpenTarget,
    kind: LoadKind,
    ticket: Ticket
  ): Promise<WorkbookFileOpenResult> {
    const early = staleTicket(ticket);
    if (early) return early;
    // A compound file or other bytes that are no package never reach the editor.
    if (!(bytes[0] === 0x50 && bytes[1] === 0x4b)) {
      const refused = inspectWorkbookFile(bytes);
      return refused.ok ? { ok: false, code: 'not-a-package' } : refused;
    }
    const token = ticket.token;
    const before = binding?.store ?? shownStore();
    let loads = 0;
    // Saves are refused from here: no load callback can write with the old binding.
    opening += 1;
    publish();
    // A state listener can open, close, load, or edit: the ticket must still hold.
    const reentered = staleTicket(ticket);
    if (reentered) {
      opening -= 1;
      publish();
      return reentered;
    }
    const off = editor.on('change', (change) => {
      if (change.source) loads += 1;
    });
    let snapshot: EditorSnapshot;
    const request: LoadRequest = { store: null };
    try {
      // Only the engine's own load reports the store that it committed.
      const pickedLoad = pickedLoadOf(editor);
      snapshot = pickedLoad ? await pickedLoad(bytes, request) : editor.snapshot();
    } finally {
      off();
      opening -= 1;
    }
    let inventory: WorkbookFileInventory;
    try {
      if (closed) return { ok: false, code: 'session-closed' };
      const store = shownStore();
      if (token !== latest) {
        // A later request decides the binding. A document that the session no longer shows
        // ends it now, so that no save goes to its destination.
        if (binding && store !== binding.store) {
          unbind();
          detached = true;
        }
        return { ok: false, code: 'open-superseded' };
      }
      // Only the store that this load committed, and that the editor still shows, is the
      // session's document.
      const ours = snapshot.status === 'ready' && store !== null && request.store === store;
      if (!ours) {
        // The document that the session bound is still shown: keep its binding.
        if (binding && store !== binding.store) {
          unbind();
          detached = true;
        }
        // A load by another caller replaced this one and still runs.
        if (editor.snapshot().status === 'loading') return { ok: false, code: 'open-superseded' };
        // Another document settled during the open: the session binds none.
        if (loads > 0 && store !== null && store !== before)
          return { ok: false, code: 'open-ambiguous' };
        // Read the bytes again only on this path, for the reason of the refusal.
        const refused = inspectWorkbookFile(bytes);
        if (!refused.ok) return refused;
        return {
          ok: false,
          code: 'open-failed',
          ...(snapshot.failure ? { detail: snapshot.failure.code } : {}),
        };
      }
      const pkg = editingOf(editor)?.target?.pkg;
      const found = pkg ? inspectWorkbookPackage(pkg) : null;
      if (!found || !found.ok) {
        unbind();
        detached = true;
        return found ?? { ok: false, code: 'open-failed' };
      }
      inventory = found;
      bind(store, found, target, kind);
    } finally {
      publish();
    }
    // The final notification can open or close a document synchronously. An open succeeds
    // only if its own workbook is still ready and still bound after all listeners return.
    if (closed) return { ok: false, code: 'session-closed' };
    const current = editor.snapshot();
    if (
      token !== latest ||
      current.status !== 'ready' ||
      binding?.store !== request.store ||
      shownStore() !== request.store
    )
      return { ok: false, code: 'open-superseded' };
    return { ok: true, inventory, snapshot: current };
  }

  // A target is copied at the call, with the functions of its destination: a host that changes
  // its objects later changes nothing. Null for a destination with no version and write.
  const newTarget = (target: WorkbookNewTarget): WorkbookOpenTarget | null => {
    if (target.destination === undefined) return {};
    const destination = destinationOf(target.destination);
    return destination ? { destination } : null;
  };
  const openTarget = (target: WorkbookOpenTarget): WorkbookOpenTarget | null => {
    const copied = newTarget(target);
    const version = target.version;
    if (copied === null || (version != null && typeof version !== 'string')) return null;
    return { ...copied, ...(version !== undefined ? { version } : {}) };
  };
  const badTarget: WorkbookFileOpenResult = { ok: false, code: 'bad-destination' };

  /** Run a request that loads. A throw anywhere in it gives `open-failed`, never a rejection. */
  async function typed(
    request: () => Promise<WorkbookFileOpenResult>
  ): Promise<WorkbookFileOpenResult> {
    try {
      return await request();
    } catch (cause) {
      return { ok: false, code: 'open-failed', detail: String(cause) };
    }
  }

  return {
    // Each request reads its arguments first, synchronously at the call, before any wait.
    open: (bytes, target = {}) =>
      typed(async () => {
        const copied = openTarget(target);
        const refused = refuseLoad();
        if (refused) return refused;
        if (!copied) return badTarget;
        // The session's own copy of the exact view, before any wait: a host that reads its next
        // file into the same array during the open changes nothing. A detached buffer or any
        // other value gives `not-a-package`, and a value past the read limit is never copied.
        const own = ownedBytes(bytes);
        return own.ok ? load(own.bytes, copied, 'opened', reserve()) : own;
      }),
    openBlank: (target = {}) =>
      typed(async () => {
        const copied = newTarget(target);
        const sheetName = target.sheetName;
        const refused = refuseLoad();
        if (refused) return refused;
        if (!copied) return badTarget;
        const name = sheetName ?? editorTextOf(editor)('sheetTabs.newSheetName', { n: 1 });
        const made = blankWorkbook(name);
        return made.ok ? load(made.bytes, copied, 'new', reserve()) : made;
      }),
    openFromTemplate: (template, resets = [], target = {}) =>
      typed(async () => {
        const copied = newTarget(target);
        const refused = refuseLoad();
        if (refused) return refused;
        if (!copied) return badTarget;
        // The template and the resets are read here, before any wait, into new bytes.
        const made = workbookFromTemplate(template, resets);
        return made.ok ? load(made.bytes, copied, 'new', reserve()) : made;
      }),
    async recoveries() {
      try {
        return recovery ? (await recovery.store.list()).map((c) => Object.freeze({ ...c })) : [];
      } catch {
        return [];
      }
    },
    restoreRecovery: (copy, target = {}) =>
      typed(async () => {
        const copied = openTarget(target);
        return copied ? restore(copy, copied) : badTarget;
      }),
    async discardRecovery(copy) {
      if (!recovery) return false;
      try {
        const selected = choice(copy);
        return selected ? await recovery.store.remove(selected) : false;
      } catch {
        return false;
      }
    },
    save(opts) {
      return refuseSave() ?? binding!.saves.save(opts);
    },
    saveCopy(destination) {
      return refuseSave() ?? binding!.saves.saveCopy(destination);
    },
    resumeAutosave: () => binding?.saves.resumeAutosave(),
    state: () => state,
    work: () => binding?.saves.work() ?? null,
    subscribe(listener) {
      listeners.add(listener);
      return () => listeners.delete(listener);
    },
    close() {
      if (closed) return;
      closed = true;
      offLoad();
      unbind();
      publish();
    },
  };

  /**
   * The refusal of a save at its call, before it joins or queues a request: no binding, an open
   * that runs, or an open cell edit. A save never takes the result of an earlier request while a
   * cell edit is open, and a save after the edit closed never gets the refusal of an earlier one.
   */
  function refuseSave(): Promise<WorkbookSaveResult> | null {
    if (closed || !binding) return Promise.resolve(closedResult);
    if (opening > 0) return Promise.resolve(openingResult);
    if (editor.snapshot().editing) return Promise.resolve(editOpenResult);
    return null;
  }

  // Pin the record that the user chose. A fresh lookup by id could name another document.
  function choice(copy: RecoveryCopy): RecoveryCopy | null {
    const held = Object.freeze({ ...copy });
    return typeof held.id === 'string' &&
      Number.isSafeInteger(held.sequence) &&
      (held.owner === undefined || typeof held.owner === 'string')
      ? held
      : null;
  }

  async function restore(
    copy: RecoveryCopy,
    target: WorkbookOpenTarget
  ): Promise<WorkbookFileOpenResult> {
    const refused = refuseLoad();
    if (refused) return refused;
    // A restore during another open or load cannot tell which document it replaces.
    if (opening > 0 || editor.snapshot().status === 'loading')
      return { ok: false, code: 'file-opening' };
    // The ticket is taken before the read: a later open, load, edit, or cell edit wins.
    const ticket = reserve();
    let bytes: Uint8Array | null = null;
    try {
      const selected = choice(copy);
      bytes = recovery && selected ? await recovery.store.get(selected) : null;
    } catch {
      bytes = null;
    }
    const stale = staleTicket(ticket);
    if (stale) return stale;
    // The session's own copy, also of an array of another window: the store keeps its own.
    const own = bytes === null ? null : ownedBytes(bytes);
    if (!own || (!own.ok && own.code === 'not-a-package'))
      return { ok: false, code: 'no-recovery-copy' };
    return own.ok ? load(own.bytes, target, 'restored', ticket) : own;
  }
}
