// The editor owns the store, view and grid. Adapters render each snapshot.
// Each edit makes one undo step or reports a refusal. Resolve the host window at use time.

import type { GridPoint, GridSelection } from '../contracts/index.ts';
import { sheetIndex, workbookIndex, xmlPartOf, type StoreChange } from '../store/index.ts';
import { EN_US, sameNumberLocale, type NumberLocale } from '../cascade/index.ts';
import { mergedRanges, zoomProfile, type SheetLayout } from '../layout/index.ts';
import { forgetLongTexts } from '../layout/cell-text.ts';
import { createPictureStore } from '../output/index.ts';
import { EditorFonts, type FontMeasurer } from './editor-fonts.ts';
import type { FontReport } from './substitute-fonts.ts';
import { hostTimers, hostWindowOf, registerEditorHost, type HostTimers } from './host-realm.ts';
import { buildSurface, clearSurface, focusSurface } from './grid-surface.ts';
import type { StageBox, SurfaceElements } from './grid-surface.ts';
import { scrollViewToShow } from './view-map.ts';
import { accessibleLabels, bindSurface, paintWindow } from './surface-render.ts';
import { layoutWindow, openingView, type SheetView } from './surface-render.ts';
import { shownGeneralOf } from './decimal-selection.ts';
import { commitForPress, commitForTab, keepsForSheet } from './formula-binding.ts';
import { openBarOf, pickingWords } from './formula-binding.ts';
import { GridPointer } from './grid-pointer.ts';
import { englishText } from './english.ts';
import { followSheets, SheetCommands, sheetStepAnnouncement } from './sheet-commands.ts';
import { WorkbookClipboard, type CopyResult, type PasteData } from './clipboard.ts';
import { SurfaceScroll, extentReaching, surfaceExtent } from './scroll-extent.ts';
import { paintedGrid, runResize, type ResizeAxis } from './grid-resize.ts';
import { runFit } from './grid-fit.ts';
import {
  clampPoint,
  extendTo,
  historyGridSelection,
  selectBand,
  selectionWords,
  stepAnnouncement,
  selectCell,
  openingSelection,
  type Merges,
} from './selection.ts';
import type { CellEditMode, EditMove, EditTextOptions } from './cell-editor.ts';
import { goTo } from './go-to.ts';
import { saveInSlices, saveNow } from './editor-save.ts';
import { LivePreviews, type SheetPreviewOptions } from './sheet-preview.ts';
import { openedStore, readError, readWorkbookForLoad, registerPickedLoad } from './load-steps.ts';
import type { LoadRequest, LoadSource } from './load-steps.ts';
import { readHeadings, sheetOpening } from './sheet-opening.ts';
import { CellEditing, registerEditing, type EditTarget } from './cell-editing.ts';
import { LiveAnnouncer } from './live-announcer.ts';
import { moveAfterCommit } from './grid-keys.ts';
import { TabReturn } from './tab-return.ts';
import { heldEntry } from './held-entry.ts';
import type { EditResult } from './cell-input.ts';
import type { FormatPatch, HistorySelection, StructuralOpName } from '../store/index.ts';
import type { FormatToggle, MergeOptions } from '../automation/index.ts';
import { selectionRanges } from '../automation/structure-commands.ts';
import type { SavedWorkbook, XlsxEditorInstance } from './editor-instance.ts';
import { rangesSelection, type RangeInput } from './selection-ranges.ts';
import { shownPlace } from './shown-cells.ts';
import { shownSelection } from './shown-selection.ts';
import { NO_FACTS, dataEdge, hiddenLinesOf, sheetFacts } from './sheet-facts.ts';
import type { HiddenLines, SheetFacts } from './sheet-facts.ts';
import { ConditionalCut } from './conditional-cut.ts';
import { WheelZoom } from './wheel-zoom.ts';
import { cellAnnouncement, selectionAnnouncement } from './cell-announcement.ts';
import {
  EMPTY_SNAPSHOT,
  cellFont,
  type EditorFailure,
  type EditorMode,
  type EditorSnapshot,
  type XlsxEditorOptions,
} from './editor-model.ts';
import { clampZoom, zoomStepFrom } from './zoom-steps.ts';
import { connectedValues } from './connected-values.ts';
import { draftSnapshot, editorSnapshot } from './editor-snapshot.ts';

export type { XlsxEditorInstance } from './editor-instance.ts';
import type { Opened } from './opened-workbook.ts';
import { carryTables } from './table-feedback.ts';
import { workbookBytes } from '../store/package/workbook-bytes.ts';
import { EditorListeners } from './editor-events.ts';
import { editorCommand, guardCommands } from './command-boundary.ts';
import { noteModeChange } from './delayed-command.ts';

/** The editor behind `createXlsxEditor` (`create-editor.ts`). @internal */
export class Editor implements XlsxEditorInstance {
  private readonly options: XlsxEditorOptions;
  private readonly events = new EditorListeners(this, () => this.edits.dropRefusal);
  private state: EditorSnapshot = EMPTY_SNAPSHOT;
  private opened: Opened | null = null;
  private active = -1;
  private readonly fonts: EditorFonts;
  private readonly previews = new LivePreviews(() => ({
    opened: this.state.status === 'ready' ? this.opened : null,
    measurer: this.measurer,
    locale: this.numberLocale,
    active: this.active,
    route: this.edits.route,
  }));
  private numberLocale: NumberLocale;
  private host: HTMLElement | null = null;
  private els: SurfaceElements | null = null;
  private readonly timers: HostTimers;
  private frame: number | null = null;
  private layout: SheetLayout | null = null;
  // One receipt can invalidate the layout and resize the status strip before the next paint.
  private priorPaint: SheetLayout | null = null;
  private readonly conditionalCut = new ConditionalCut(() => this.publish());
  private readonly live = new LiveAnnouncer(() => this.els?.live, this.words.bind(this));
  private box: StageBox | null = null;
  private readonly wheelZoom = new WheelZoom();
  private pendingReveal: GridPoint | null = null; // Reveal after layout becomes available.
  private readonly scroll = new SurfaceScroll({
    scroller: () => this.els?.scroller ?? null,
    view: () => this.view(),
    scale: (zoom) => zoomProfile(zoom).pixelsPerInch / 72,
    scrolled: () => {
      this.pointer.scrolled();
      this.schedule();
    },
  });
  private loadToken = 0;
  private settled: Partial<EditorSnapshot> | null = null; // The state before the running load.
  private resize: ResizeObserver | null = null;
  private offPictures: (() => void) | null = null;
  private readonly pointer: GridPointer;
  private readonly cleanups: (() => void)[] = [];
  private destroyed = false;
  private readonly edits: CellEditing;
  private readonly sheetOps: SheetCommands;
  private readonly clipboard: WorkbookClipboard;
  private offStore: (() => void) | null = null;
  readonly tabReturn = new TabReturn();
  readonly holdsEntry = () => heldEntry(this.edits) !== null;

  constructor(options: XlsxEditorOptions) {
    this.options = options;
    this.fonts = new EditorFonts(options.fonts);
    this.numberLocale = options.numberLocale ?? EN_US;
    if (options.mode === 'view') this.state = { ...EMPTY_SNAPSHOT, mode: 'view' };
    this.timers = hostTimers(() => this.host);
    registerEditorHost(this, () => this.host);
    this.edits = new CellEditing({
      target: () => this.editTarget(),
      viewing: () => this.state.mode === 'view',
      loading: () => this.state.status === 'loading',
      locale: () => this.numberLocale,
      t: this.t,
      surface: () => (this.els ? { grid: this.els.scroller } : null),
      say: (text) => this.live.say(text),
      holds: (text) => this.live.holds(text),
      silence: () => this.live.silence(),
      unsay: (words) => this.live.unsay(words),
      merges: () => this.mergesOf(this.active),
      cellFont: (cell) => cellFont(this.opened, this.active, cell, this.measurer),
      shownGeneral: () => this.shown(),
      resultsChanged: () => {
        if (!this.edits.editing) this.live.resultsChanging();
        this.previews.repaint();
      },
      confirm: (text) => this.live.confirm(text, !this.state.selectionSingle),
      publish: () => this.publish(),
      publishDraft: () => {
        this.state = { ...this.state, ...draftSnapshot(this.edits) };
        this.events.notify();
      },
      schedule: () => this.schedule(),
      render: () => this.render(),
      showSheet: (index) => this.showSheet(index, 'edit'),
      reveal: (cell, opens) => (opens && this.pointer.formula?.dragging) || this.reveal(cell),
      moveFrom: (cell, move, inRange) => {
        if (this.view()) moveAfterCommit(this, cell, move, inRange);
      },
      restore: (step, selection, sheet, label, changed) =>
        this.restore(step, selection, sheet, label, changed),
    });
    this.sheetOps = new SheetCommands({
      edits: this.edits,
      index: () => this.opened?.index ?? null,
      active: () => this.active,
      t: (key, params) => this.t(key, params),
      show: (index) => this.setActiveSheet(index, false),
      announce: (text) => this.live.say(text),
    });
    this.clipboard = new WorkbookClipboard({
      edits: this.edits,
      target: () => this.editTarget(),
      locale: () => this.numberLocale,
      merges: () => this.mergesOf(this.active),
      select: (anchor, focus) => this.select(anchor, focus),
      announce: (text) => this.live.say(text),
      repaint: () => this.schedule(),
      t: (key, params) => this.t(key, params),
      conditionalCut: this.conditionalCut,
    });
    registerEditing(this, this.edits);
    registerPickedLoad(this, (bytes, request) => this.loadBytes(bytes, request ?? { store: null }));
    this.pointer = new GridPointer({
      painted: () => paintedGrid(this.els, this.box, this.layout, this.view(), this.part()),
      scene: () => [this.view(), this.view()?.zoom, this.measurer, this.numberLocale],
      // A drag ends when the open, the shown sheet, the revision, the zoom, or the mode changes.
      state: () =>
        `${this.loadToken}:${this.active}:${this.opened?.store.revision ?? -1}:${this.view()?.zoom}:${this.state.mode}`,
      current: () => {
        const view = this.view();
        return view ? { ...view, sheet: this.active } : null;
      },
      setSelection: (selection, focus, reveal) => this.setSelection(selection, focus, reveal),
      select: (anchor, focus) => this.select(anchor, focus),
      extend: (to) => this.extend(to),
      revealNext: (cell) => this.schedule(cell),
      merges: () => this.mergesOf(this.active),
      commitOpenEdit: () => commitForPress(this.edits),
      focus: () => this.focus(),
      dragEnded: () => this.view()?.held && this.schedule(),
      showRefusal: (refusal) => void this.edits.refuse(refusal),
      hasContextMenu: () => this.events.hasContextMenu(),
      resize: (axis, first, last, size) => this.resizeAxis(axis, first, last, size),
      sizeState: () => this.state,
    });
    const guarded = [this, this.edits, this.sheetOps, this.clipboard, this.pointer];
    guardCommands(this.events.commands, ...guarded); // Each method is one command.
  }

  // ------------------------------------------------------------------ state

  snapshot(): EditorSnapshot {
    return this.state;
  }

  readonly subscribe: XlsxEditorInstance['subscribe'] = this.events.subscribe;
  readonly on: XlsxEditorInstance['on'] = this.events.on;

  // Use the English catalog when the host supplies no translator.
  private readonly t = (key: string, params?: Readonly<Record<string, string | number>>): string =>
    (this.options.translate ?? englishText)(key, params);

  private get measurer(): FontMeasurer | null {
    return this.fonts.measurer;
  }

  private view(): SheetView | undefined {
    return this.opened?.views.get(this.active);
  }

  private publish(patch: Partial<EditorSnapshot> = {}, restore = false): void {
    this.state = editorSnapshot(
      this.state,
      patch,
      this.opened,
      this.active,
      this.view(),
      this.edits,
      this.conditionalCut,
      this.numberLocale,
      this.shown
    );
    this.events.notify(restore);
  }

  // ------------------------------------------------------------------ open

  async setFonts(fonts: XlsxEditorOptions['fonts']): Promise<EditorFailure | null> {
    if (this.fonts.holds(fonts)) return null;
    try {
      await this.fonts.replace(fonts);
    } catch (cause) {
      return { code: 'fonts', detail: String(cause) };
    }
    if (this.destroyed) return null;
    this.layout = null;
    this.registerFaces();
    this.publish();
    this.repaint();
    return null;
  }

  fontReport(): FontReport {
    return this.fonts.report;
  }

  setNumberLocale(locale: NumberLocale | undefined): void {
    const next = locale ?? EN_US;
    if (sameNumberLocale(next, this.numberLocale)) return;
    this.numberLocale = next;
    this.layout = null;
    this.publish();
    this.repaint();
  }

  load(source: Uint8Array | ArrayBuffer): Promise<EditorSnapshot> {
    return this.loadBytes(source, null);
  }

  /** With `keep` (`openPickedWorkbook`), a failed file keeps the workbook and its open edit. */
  private async loadBytes(source: LoadSource, keep: LoadRequest | null) {
    if (this.destroyed) return Promise.resolve().then(() => this.state); // After the release.
    const token = (this.loadToken += 1);
    const { status, failure } = this.state;
    if (status !== 'loading') this.settled = { status, failure };
    const kept = keep && this.opened ? this.settled : null;
    // A new workbook drops the open edit at once, and the old announcement goes.
    this.live.clear();
    if (!kept) this.edits.drop();
    this.publish({ status: 'loading', failure: null });
    const bytes = source instanceof Promise ? await source.catch(readError) : source;
    const wanted = () => token === this.loadToken && !this.destroyed;
    const fontError = await this.fonts.ensure().then(() => null, String);
    if (!wanted()) return this.state;
    if (fontError !== null)
      return this.failLoad({ code: 'fonts', detail: fontError }, kept) ?? this.state;
    const given = 'error' in bytes ? bytes : workbookBytes(bytes);
    const read = await readWorkbookForLoad(given, this.host, wanted);
    if (!read || !wanted()) return this.state; // A destroy or a newer load during the read.
    if (!read.ok || (kept && read.first < 0))
      return this.failLoad(read.ok ? { code: 'no-worksheet' } : read.failure, kept) ?? this.state;
    // The automatic command ends at the first await. Notify listeners only after the
    // store, view and subscription all belong to the same workbook.
    editorCommand(this, () => {
      const { pkg, index, sheets, first, facts } = read;
      if (kept) this.edits.drop();
      this.edits.settleLoad();
      this.release();
      const win = this.host ? hostWindowOf(this.host) : undefined;
      const pictures = createPictureStore(read.pkg, win);
      this.offPictures = pictures.onReady(this.repaint);
      const store = openedStore(read.pkg, keep);
      this.offStore = store.subscribe((change) => this.onStoreChange(store, change));
      this.opened = { ...facts, store, pkg, index, sheets, pictures, views: new Map() };
      if (first < 0) {
        this.active = -1;
        this.fail({ code: 'no-worksheet' });
        return;
      }
      this.active = first;
      this.ensureView(first);
      this.publish({ status: 'ready', failure: null });
      this.registerFaces();
      this.schedule();
    });
    return this.state;
  }

  close(): void {
    this.loadToken += 1;
    this.edits.drop();
    this.release();
    this.active = -1;
    this.publish({ status: 'empty', failure: null });
    this.schedule();
  }

  /**
   * A failed load closes the previous workbook; with `kept`, it stays, with its open edit and
   * `open-failed`. A command: its listeners act before it returns, so read the state after (`??`).
   */
  private failLoad(failure: EditorFailure, kept: Partial<EditorSnapshot> | null): null {
    if (kept) {
      this.publish(kept, true);
      this.schedule();
      this.edits.refuseOpen();
      return null;
    }
    this.edits.settleLoad();
    this.release();
    this.active = -1;
    this.fail(failure);
    return null;
  }

  private fail(failure: EditorFailure): void {
    this.publish({ status: 'failed', failure });
    this.schedule();
  }

  private release(): void {
    this.edits.route?.workbookClosed();
    this.pointer.reset();
    this.clipboard.reset();
    this.offStore?.();
    this.offStore = null;
    this.offPictures?.();
    this.offPictures = null;
    this.opened?.pictures.dispose();
    this.opened = null;
    this.previews.clear();
    this.priorPaint = null;
    this.layout = null;
    this.pendingReveal = null;
    forgetLongTexts();
  }

  private ensureView(sheet: number): SheetView {
    const o = this.opened!;
    let view = o.views.get(sheet);
    if (view) return view;
    const opening = sheetOpening(o.pkg, o.index.sheets[sheet]!.partName);
    const at = [this.mergesOf(sheet), this.hidden(), shownPlace(this.part(sheet))] as const;
    view = openingView(opening, openingSelection(sheet, opening, ...at));
    o.views.set(sheet, view);
    return view;
  }

  private part = (sheet = this.active) =>
    xmlPartOf(this.opened?.pkg ?? { parts: new Map() }, this.opened?.index.sheets[sheet]?.partName);

  private mergesOf(sheet: number): Merges {
    const part = this.part(sheet);
    return part ? mergedRanges(part.root).ranges : [];
  }

  // ------------------------------------------------------------------ commands

  /** `opens`: a reference selected in the formula bar can open an edit (`keepsForSheet`). */
  setActiveSheet(index: number, opens = true): boolean {
    const s = this.opened?.sheets[index];
    // While another open runs, the shown workbook is about to go: no view command applies.
    if (!s || !s.visible || !s.worksheet || this.state.status !== 'ready') return false;
    if (index === this.active) return true;
    if (!keepsForSheet(this.edits, index, opens) && !commitForTab(this.edits).ok) return false;
    this.showSheet(index, 'tab');
    if (this.edits.visiting) this.live.say(pickingWords(this.t, this.edits));
    this.publish();
    this.schedule();
    return true;
  }

  setZoom(zoom: number): void {
    const view = this.view();
    if (!view || this.state.status !== 'ready') return;
    const next = clampZoom(zoom);
    if (next === view.zoom) return;
    view.zoom = next;
    this.layout = null;
    // A zoom cancels a resize drag, and its guide goes now, not at the next pointer move.
    this.pointer.syncResize();
    this.scroll.restore();
    this.live.say(this.t('grid.zoom', { percent: Math.round(next * 100) }));
    this.publish();
    this.schedule();
  }

  zoomStep(direction: 1 | -1): void {
    const view = this.view();
    if (view) this.setZoom(zoomStepFrom(view.zoom, direction));
  }

  select(anchor: GridPoint, focus?: GridPoint, reveal?: GridPoint): boolean {
    return this.selectRanges([{ anchor, focus }], reveal);
  }

  /** `reveal`, for the engine's callers: the cell to scroll to, or `active` (`rangesSelection`). */
  selectRanges(ranges: readonly RangeInput[], reveal?: GridPoint | 'active'): boolean {
    const ready = this.view() && this.state.status === 'ready';
    const place = reveal === 'active' ? shownPlace(this.part()) : undefined;
    const made = ready ? rangesSelection(this.active, ranges, this.merges, place) : null;
    if (!made || !this.edits.commitOpenEdit().ok) return false;
    const to = reveal === 'active' ? made.selection.active : reveal && clampPoint(reveal);
    this.setSelection(made.selection, made.focus, to ?? made.focus);
    return true;
  }

  setMode(mode: EditorMode): boolean {
    const change = mode !== this.state.mode;
    // A switch to view mode commits an open edit first. A refused commit keeps the editor open
    // with its text and shows the reason, and the switch is refused, as `select` refuses. While
    // an input method composes, it is refused with no word: the user did not ask for it.
    if (change && mode === 'view' && (this.edits.composing || !this.edits.commitOpenEdit().ok))
      return false;
    if (change) this.edits.clearRefusal();
    // Only a change, not the same mode again, refuses a delayed command (`noteModeChange`).
    if (change) noteModeChange(this);
    this.els?.scroller.setAttribute('aria-readonly', String(mode === 'view'));
    this.publish({ mode, modeRequests: this.state.modeRequests + 1 });
    // A switch to view mode cancels a resize drag, and its guide goes.
    this.pointer.syncResize();
    return true;
  }

  focus(): void {
    focusSurface(openBarOf(this.edits) ?? this.edits.input ?? this.els?.scroller);
  }

  dismissRefusal(): void {
    if (this.edits.refusal) this.edits.dismiss();
  }

  // ------------------------------------------------------------------ editing

  /** The store revision changed: follow it, and paint the new values. */
  private onStoreChange(store: Opened['store'], change: StoreChange): void {
    const o = this.opened;
    if (!o || o.store !== store) return;
    this.live.storeChanging(() => this.selectionText(true, o));
    o.replacements.follow(o.pkg, store, change);
    carryTables(o.pkg, store.package, change.parts);
    const index = workbookIndex(store.package);
    if (!index) return;
    // A sheet op or its undo moves sheets: each view and the shown sheet follow their sheet.
    const shown = o.index.sheets[this.active]?.partName;
    const next = followSheets(o, store.package, index, this.active);
    this.opened = { ...o, pkg: store.package, index, sheets: next.sheets, views: next.views };
    this.active = next.active;
    readHeadings(next.views, store.package, index);
    const replaced = index.sheets[this.active]?.partName !== shown;
    if (replaced && this.active >= 0) {
      this.ensureView(this.active);
      this.scroll.restore();
    }
    this.edits.followSheets(replaced);
    if (this.edits.route && this.layout) this.priorPaint = this.layout;
    this.layout = null;
    this.pointer.followStore(change);
    this.publish();
    this.schedule();
  }

  /** The workbook and sheet that an edit applies to, when one is ready. */
  private editTarget(): EditTarget | null {
    const o = this.opened;
    const view = this.view();
    const entry = o?.index.sheets[this.active];
    if (!o || !view || !entry || this.state.status !== 'ready') return null;
    const [{ store, pkg, index }, { selection, focus }] = [o, view];
    const revision = store.revision;
    return { store, pkg, index, sheet: this.active, entry, selection, focus, revision };
  }

  enterValue(text: string, at?: GridPoint): EditResult {
    return this.edits.enterValue(text, at);
  }

  clearValues(): EditResult {
    return this.edits.clearValues();
  }

  applyFormat(patch: FormatPatch): EditResult {
    return this.edits.applyFormat(patch);
  }

  clearFormats(): EditResult {
    return this.edits.clear('formats');
  }

  clearAll(): EditResult {
    return this.edits.clear('all');
  }

  toggleFormat(which: FormatToggle): EditResult {
    return this.edits.toggleFormat(which);
  }

  insertRows(): EditResult {
    return this.edits.structure('insertRows');
  }

  deleteRows(): EditResult {
    return this.edits.structure('deleteRows');
  }

  insertColumns(): EditResult {
    return this.edits.structure('insertColumns');
  }

  deleteColumns(): EditResult {
    return this.edits.structure('deleteColumns');
  }

  mergeCells(options: MergeOptions = {}): EditResult {
    const r = this.edits.merge(options);
    const range = r.ok ? this.view()?.selection.range : undefined;
    if (range) this.select(range.start, range.end, range.start);
    return r;
  }

  unmergeCells(): EditResult {
    return this.edits.merge('unmerge');
  }

  setShowHeadings(show: boolean): EditResult {
    const sheet = this.opened?.index.sheets[this.active]?.name ?? '';
    return this.edits.run([{ op: 'setShowHeadings', sheet, show }]);
  }

  addSheet(name?: string): EditResult {
    return this.sheetOps.add(name);
  }

  renameSheet(index: number, name: string): EditResult {
    return this.sheetOps.rename(index, name);
  }

  deleteSheet(index: number): EditResult {
    return this.sheetOps.delete(index);
  }

  moveSheet(index: number, to: number): EditResult {
    return this.sheetOps.move(index, to);
  }

  copy(): CopyResult {
    return this.clipboard.copy();
  }

  cut(): CopyResult {
    return this.clipboard.cut();
  }

  paste(data: PasteData): EditResult {
    return this.clipboard.paste(data);
  }

  /** Escape on the grid: end a pending copy or cut (`endPending`). @internal */
  escape(): boolean {
    return this.clipboard.endPending();
  }

  setColumnWidth(first: number, last: number, width: number): EditResult {
    return this.resizeAxis('columns', first, last, width);
  }

  setRowHeight(first: number, last: number, height: number): EditResult {
    return this.resizeAxis('rows', first, last, height);
  }

  private resizeAxis(axis: ResizeAxis, first: number, last: number, size: number | 'fit') {
    if (size === 'fit') {
      const zoom = this.view()?.zoom;
      return runFit(this.edits, axis, [first, last], this.measurer, this.numberLocale, zoom);
    }
    const sheet = this.opened?.index.sheets[this.active]?.name;
    return runResize(this.edits, sheet, axis, first, last, size);
  }

  /** A structural command from the key table. */
  structure(name: StructuralOpName): void {
    this.edits.structure(name);
  }

  undo(): EditResult {
    return this.edits.undo();
  }

  redo(): EditResult {
    return this.edits.redo();
  }

  /** Restore the view. Undo and redo announce the selection with the history step. */
  private showSheet(index: number, from: 'edit' | 'tab' | 'history'): void {
    this.edits.clearRefusal();
    this.active = index;
    this.pendingReveal = null;
    this.ensureView(index);
    this.layout = null;
    this.pointer.syncResize();
    this.scroll.restore();
    if (from !== 'history') this.live.selected(true);
    if (from === 'edit') this.schedule();
  }

  /**
   * After an undo or a redo: take the history entry's selection on its sheet and reveal its active
   * cell, not a band end. One announcement names the step, a sheet not shown, and the selection.
   */
  private restore(
    step: 'undo' | 'redo',
    s: HistorySelection | null,
    of: string | null,
    label: string | null,
    changed: string | null
  ): void {
    const sheets = this.opened?.sheets;
    const sheet = s ? (this.opened?.index.sheets.findIndex((e) => e.name === s.sheet) ?? -1) : -1;
    const shown = sheet >= 0 && sheets?.[sheet]?.visible === true && !!sheets[sheet]!.worksheet;
    const moved = shown && sheet !== this.active;
    if (moved) this.showSheet(sheet, 'history');
    const view = shown ? this.view() : undefined;
    if (s && view) {
      const h = historyGridSelection(s, this.active);
      Object.assign(view, shownSelection(h.selection, h.focus, this.hidden(), this.merges));
      this.reveal(view.selection.active);
    }
    const text = view ? this.selectionText() : undefined;
    const cell = this.live.changed(() => this.selectionText(true));
    // A step on a sheet not shown names it, also hidden or with no selection, and keeps selection.
    const name = s?.sheet ?? of ?? undefined;
    const shownName = this.opened?.index.sheets[this.active]?.name;
    const named = moved || name !== shownName ? name : undefined;
    // A sheet op names its change and the sheet that shows after the step.
    const words = this.view() ? this.selectionText() : undefined;
    const shownStep =
      shownName !== undefined && words !== undefined
        ? { sheet: shownName, selection: words }
        : undefined;
    this.live.say(
      sheetStepAnnouncement(this.t, step, label, changed, shownStep) ??
        stepAnnouncement(this.t, step, text, named, cell)
    );
    this.publish();
    this.schedule();
  }

  save(): Uint8Array<ArrayBuffer> | null {
    return saveNow(this.edits, ...this.saveTarget());
  }

  saveInTasks(): Promise<SavedWorkbook | null> {
    return saveInSlices(this.edits, this.host, ...this.saveTarget());
  }

  /** The workbook when a save starts (none while a load fails or runs), and if it is still open. */
  private saveTarget() {
    const token = this.loadToken;
    const store = this.state.status === 'ready' ? (this.opened?.store ?? null) : null;
    return [store, () => token === this.loadToken && !this.destroyed] as const;
  }

  renderPreview(element: HTMLElement, options?: SheetPreviewOptions): boolean {
    if (!this.host) this.fonts.register(element.ownerDocument, this.repaint);
    return this.previews.render(element, options);
  }

  beginEdit(text?: string, mode?: CellEditMode): EditResult {
    return this.edits.begin(text, mode);
  }

  commitEdit(move?: EditMove): EditResult {
    return move === undefined ? this.edits.commit() : this.edits.commitMoving(move);
  }

  setEditText(text: string, options?: EditTextOptions): EditResult {
    return this.edits.typeInBar(text, options?.composing === true);
  }

  selectReference(reference: string): EditResult {
    const o = this.opened;
    const shown = o && this.state.status === 'ready' ? { ...o, active: this.active } : null;
    return goTo(reference, this.edits, shown, this);
  }

  cancelEdit(): void {
    this.edits.cancel();
  }

  attach(element: HTMLElement): void {
    if (this.destroyed || this.host === element) return;
    this.detach();
    this.host = element;
    element.replaceChildren();
    const els = buildSurface(element);
    this.els = els;
    this.edits.attach(els.stage);
    bindSurface(this.cleanups, els, {
      editor: this,
      pointer: this.pointer,
      input: () => this.edits.input ?? null,
      stage: () => this.els?.stage ?? null,
      beginEdit: (text, mode) => void this.beginEdit(text, mode),
      onScroll: () => this.scroll.onScroll(),
      exitHint: () => this.t('grid.exitHint'),
      live: this.live,
      menus: this.events,
      onWheel: (e) => {
        this.pointer.wheel();
        this.wheelZoom.handle(e, (step) => this.zoomStep(step));
      },
    });
    const win = hostWindowOf(element);
    if (typeof win.ResizeObserver === 'function') {
      this.resize = new win.ResizeObserver(() => this.schedule());
      this.resize.observe(els.scroller);
    }
    if (this.opened && this.measurer) {
      this.offPictures?.();
      this.opened.pictures.dispose();
      const pictures = createPictureStore(this.opened.pkg, win); // Decode in the new window.
      this.opened = { ...this.opened, pictures };
      this.offPictures = pictures.onReady(this.repaint);
    }
    this.registerFaces();
    this.repaint();
  }

  detach(): void {
    this.pointer.reset();
    if (this.state.status === 'loading') this.edits.drop(); // No commit while a load runs.
    this.edits.detach();
    this.timers.cancelAnimationFrame(this.frame);
    this.frame = null;
    for (const c of this.cleanups.splice(0)) c();
    this.resize?.disconnect();
    this.resize = null;
    this.fonts.unregister();
    this.live.clear(false);
    this.host?.replaceChildren();
    this.host = null;
    this.els = null;
  }

  destroy(): void {
    if (this.destroyed) return;
    this.destroyed = true; // No load opens and no host attaches from here; a repeat does nothing.
    this.detach();
    // The listeners hear the open edit's commit or refusal on the open workbook, then it goes.
    this.events.commands.afterListeners(() => {
      this.release();
      this.state = { ...EMPTY_SNAPSHOT, mode: this.state.mode };
      this.events.clear();
    });
  }

  private registerFaces(): void {
    if (this.host) this.fonts.register(this.host.ownerDocument, this.repaint);
  }

  private readonly repaint = (): void => {
    this.schedule();
    this.previews.repaint();
  };

  private schedule(reveal = this.pendingReveal): void {
    this.pendingReveal = reveal;
    if (!this.els || this.frame !== null) return;
    this.frame = this.timers.requestAnimationFrame(() => {
      this.frame = null;
      this.render();
    });
  }

  /** The `General` text that the grid shows on the active sheet, for the decimal steps. */
  private shown = (o = this.opened) =>
    shownGeneralOf(
      o,
      this.active,
      this.measurer,
      this.view()?.zoom,
      this.numberLocale,
      connectedValues(this.edits.route, o, o?.index.sheets[this.active])
    );

  /** Paint the window now. Called from an animation frame; tests call it through `flush`. */
  render(): void {
    const els = this.els;
    if (!els) return;
    const [o, view] = [this.opened, this.view()];
    const entry = o?.index.sheets[this.active];
    els.scroller.setAttribute('aria-busy', this.state.status === 'loading' ? 'true' : 'false');
    if (!o || !view || !entry || !this.measurer) return clearSurface(els);
    this.live.settle(() => this.selectionText(true));
    els.scroller.setAttribute('aria-label', this.t('grid.label', { sheet: entry.name }));
    // Names the exit from the grid before the user needs it (`grid-exit.ts`).
    els.scroller.setAttribute('aria-description', this.t('grid.exitDescription'));
    els.scroller.setAttribute('aria-readonly', String(this.state.mode === 'view'));
    const active = selectCell(this.active, view.selection.active, this.merges).range;
    const done = layoutWindow(view, {
      pkg: o.pkg,
      sheetName: entry.name,
      previous: this.layout ?? (this.priorPaint?.sheet === entry.name ? this.priorPaint : null),
      connectedBox: this.edits.route ? this.box : null,
      connected: this.edits.route !== null,
      resultAt: connectedValues(this.edits.route, o, entry),
      headWidth: this.box?.headWidth,
      width: els.scroller.clientWidth,
      height: els.scroller.clientHeight,
      active,
      field: this.edits.visiting ? null : this.edits.field,
      merges: () => this.merges,
      drag: this.pointer.takeDragMove(),
      pointing: !!this.pointer.formula?.pointing,
      measurer: this.measurer,
      profile: zoomProfile(view.zoom),
      locale: this.numberLocale,
    });
    if (!done) return;
    const { layout, box, map, stale } = done;
    [this.priorPaint, this.layout, this.box] = [null, layout, box];
    if (layout.conditionalCut) this.conditionalCut.mark(o.store, entry.partName);
    if (view.pendingTopLeft) this.schedule();
    const pending = this.pendingReveal;
    if (pending) {
      // A reveal asked for while there was no layout: apply it, and lay out the new window.
      const at = { x: view.scrollX, y: view.scrollY };
      this.reveal(pending);
      if (view.scrollX !== at.x || view.scrollY !== at.y) return this.render();
    }
    this.scroll.size(surfaceExtent(layout, this.facts(), view.focus, box), els.extent);
    paintWindow(els, layout, {
      box,
      map,
      pictures: o.pictures,
      labels: accessibleLabels(this.t),
      selection: selectionRanges(view.selection),
      active,
      pending: this.clipboard.pendingRange(entry.partName),
      stale,
      headings: view.headings,
    });
    this.edits.place(entry.partName, map, box);
    this.pointer.keepPaint();
    this.edits.route?.viewport?.(entry.name, layout.panes);
  }

  /** Scroll so a cell shows. With no cell, a reveal that waits for the next render goes. */
  private reveal(cell?: GridPoint): void {
    const [view, layout, box] = [this.view(), this.layout, this.box];
    if (view) view.revealed = cell;
    // An edit that just committed dropped the layout: the next render reveals the cell.
    if (view) this.pendingReveal = !layout || !box ? (cell ?? null) : null;
    if (!view || !layout || !box || !cell) return;
    scrollViewToShow(layout, view, box, cell);
    // The extent grows to the cell first, so the jump is not cut short (`extentReaching`).
    if (!this.els) return this.scroll.restore();
    this.scroll.size(extentReaching(layout, this.facts(), view.focus, cell, box), this.els.extent);
  }

  /** The words of the selection for the live region, after its sheet when the sheet changed. */
  private words(sheetChanged = false) {
    const [sel, text] = [this.view()?.selection, this.selectionText()];
    const entry = this.opened?.index.sheets[this.active];
    if (!sel || text === undefined || !entry) return undefined;
    return selectionWords(this.t, sel, text, this.selectionText(true), entry.name, sheetChanged);
  }

  /** The words of the selection, or with `cell` of the active cell, of the shown sheet in `o`. */
  private selectionText(cell = false, o = this.opened): string | undefined {
    const [sel, t, at] = [this.view()?.selection, this.t, this.numberLocale];
    const entry = this.opened?.index.sheets[this.active];
    if (!sel || !o || !entry) return undefined;
    const rules = !this.conditionalCut.holds(o.store, entry.partName);
    const a = [at, t, rules, this.shown(o), connectedValues(this.edits.route, o, entry)] as const;
    if (cell) return cellAnnouncement(o.pkg, o.index, entry.partName, sel.active, ...a);
    return selectionAnnouncement(o.pkg, o.index, entry.partName, sel, this.merges, ...a);
  }

  // ------------------------------------------------------------------ input

  /** The hidden lines of the newest revision, also while the layout is stale or not built. */
  hidden(): HiddenLines {
    return hiddenLinesOf(this.opened?.pkg, this.opened?.index.sheets[this.active]?.partName);
  }

  /** Visible rows in the window, for Page Up and Page Down. */
  get pageRows(): number {
    return Math.max(1, (this.layout?.panes.at(-1)?.rows.length ?? 10) - 1);
  }

  // The members that the key table (`grid-keys.ts`) reads.

  get selection(): GridSelection {
    return this.view()!.selection;
  }

  get focusCell(): GridPoint {
    return this.view()!.focus;
  }

  get merges(): Merges {
    return this.mergesOf(this.active);
  }

  facts(): SheetFacts {
    const part = xmlPartOf(this.opened!.pkg, this.opened!.index.sheets[this.active]?.partName);
    return part ? sheetFacts(sheetIndex(part)) : NO_FACTS;
  }

  dataEdge(from: GridPoint, dRow: number, dCol: number): GridPoint {
    const part = xmlPartOf(this.opened!.pkg, this.opened!.index.sheets[this.active]?.partName);
    return part ? dataEdge(sheetFacts(sheetIndex(part)), from, dRow, dCol, this.hidden()) : from;
  }

  extend(to: GridPoint): void {
    const view = this.view();
    if (view) this.setSelection(extendTo(view.selection, to, this.merges), clampPoint(to), to);
  }

  selectAll(): void {
    this.setSelection(selectBand(this.active, 'all', 0, 0), { row: 0, col: 0 });
  }

  /** Take a selection as `select` does, and say it. `reveal`, when given, scrolls into view. */
  setSelection(selection: GridSelection, focus: GridPoint, reveal?: GridPoint): void {
    const view = this.view();
    if (!view || !this.edits.commitOpenEdit().ok) return;
    const place = shownPlace(this.part());
    Object.assign(view, shownSelection(selection, focus, this.hidden(), this.merges, place));
    this.edits.clearRefusal();
    // A new selection drops the reveal of the selection before it (a press before the next paint).
    this.reveal(reveal);
    this.live.selected();
    this.publish();
    this.schedule();
  }

  cycleSheet(direction: 1 | -1): void {
    this.sheetOps.cycle(direction);
  }
}
