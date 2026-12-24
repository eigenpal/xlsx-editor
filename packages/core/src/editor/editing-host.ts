// The types that the editing commands share with the editor that hosts them: the edit target,
// the host interface, and the history of a run. Split from `cell-editing.ts`, which re-exports
// them, so that each file stays within its line limit.

import type { GridPoint, GridSelection } from '../contracts/index.ts';
import type {
  HistorySelection,
  SheetEntry,
  TransactOptions,
  WorkbookDocumentStore,
  WorkbookOp,
  WorkbookIndex,
  XlsxPackage,
} from '../store/index.ts';
import type { NumberLocale } from '../cascade/index.ts';
import type { Merges } from './selection.ts';
import type { EditorTranslate, EditResult } from './cell-input.ts';
import type { ShownGeneralText } from './decimal-selection.ts';
import type { CellChanges } from './connected-cells.ts';
import type { ConnectedCellResults } from './connected-editor.ts';
import type { WaitingWrites } from './shown-cells.ts';

/** An open edit: the part name of its sheet, its cell, and the number locale that it opened with. */
export interface OpenEdit {
  readonly part: string;
  readonly cell: GridPoint;
  readonly locale: NumberLocale;
  readonly revision: number;
}

/** The workbook and the shown sheet that an edit applies to. */
export interface EditTarget {
  readonly store: WorkbookDocumentStore;
  readonly pkg: XlsxPackage;
  readonly index: WorkbookIndex;
  /** The position of the shown sheet. */
  readonly sheet: number;
  readonly entry: SheetEntry;
  readonly selection: GridSelection;
  /** The moving corner of the selection, which Shift+Arrow extends. */
  readonly focus: GridPoint;
  /** The store revision that `pkg` and `selection` were read at. */
  readonly revision: number;
}

/** The font of a cell's text: a CSS family list, and the size in points. */
export interface CellFont {
  readonly family: string;
  readonly sizePt: number;
}

/** What the editing commands read and call on the editor. */
export interface EditingHost {
  /** The edit target, or null when no workbook is ready to edit. */
  target(): EditTarget | null;
  /** Whether the editor is in `view` mode, where every edit command is refused. */
  viewing(): boolean;
  /** Whether a workbook loads, while every command is refused with `loading`. */
  loading(): boolean;
  /** The number locale now: it can change with `setNumberLocale`. */
  locale(): NumberLocale;
  t: EditorTranslate;
  /** The grid of the mounted surface, or null. */
  surface(): { readonly grid: HTMLElement } | null;
  /** Say `text` in the live region (`LiveAnnouncer.say`). The same text again is said again. */
  say(text: string): void;
  /** Empty the live region, so its words are not read again (`LiveAnnouncer.silence`). */
  silence(): void;
  /** Drop `words` from the live region when it still holds them (`LiveAnnouncer.unsay`). */
  unsay?(words: string): void;
  merges(): Merges;
  /** The font that the painted grid draws a cell's text with. */
  cellFont(cell: GridPoint): CellFont;
  /** The text that the grid shows for a `General` number, as the snapshot's state reads it. */
  shownGeneral?(): ShownGeneralText | undefined;
  /**
   * Say `text` at the next paint when the change of the last command leaves the words of the
   * active cell as they were (`LiveAnnouncer.confirm`).
   */
  confirm?(text: string): void;
  publish(): void;
  /** A result can arrive without a store change. */
  resultsChanged?(): void;
  /** Publish the open edit's text alone: a key in the cell editor changes nothing else. */
  publishDraft(): void;
  schedule(): void;
  render(): void;
  /** Show the sheet at `index` with its selection and its scroll, and say them. No commit runs. */
  showSheet(index: number): void;
  /**
   * Scroll so that `cell` shows. `opens`: an edit opens in the cell. When a press on the grid opens
   * it, by writing a reference from the formula bar, the scroll stays: the pressed cell and the
   * cells of its drag stay under the pointer.
   */
  reveal(cell: GridPoint, opens?: boolean): void;
  /**
   * Make the cell one step from `cell` active. With `inRange`, inside a multi-cell selection the
   * active cell moves in it and the selection stays (`cycleInRange`).
   */
  moveFrom(cell: GridPoint, move: readonly [number, number], inRange: boolean): void;
  /**
   * After a committed undo or redo: select `selection` on its sheet when there is one, and
   * announce the step. `sheet` and `label` are the sheet and the label of the history entry
   * (`addSheet`), so a sheet op can name its change. `changed` is the name of that sheet after
   * the step, which differs from `sheet` after the redo of a rename.
   */
  restore(
    step: 'undo' | 'redo',
    selection: HistorySelection | null,
    sheet: string | null,
    label: string | null,
    changed: string | null
  ): void;
}

/**
 * The history of a command that `CellEditing.run` applies, when it is not the default (the
 * shown sheet, and the selection before as the selection after). A sheet op names the sheet
 * that it changes, and a paste its target sheet, with the selection that a redo restores.
 */
export interface RunHistory {
  /**
   * The sheet that the command changes: the added, renamed, deleted, or moved sheet, or the
   * target sheet of a paste.
   */
  readonly sheet: string;
  /**
   * The selection after the command, from the selection before it. Null keeps none, so a
   * redo keeps the sheet that the editor shows.
   */
  readonly after: (before: HistorySelection) => HistorySelection | null;
  /** The selection after the command, from the workbook after it, in place of `after`. */
  readonly afterIn?: (after: XlsxPackage) => HistorySelection;
}

/**
 * A connected session (`connected-editor.ts`, server task 5.1): it sends the edits and the
 * history steps of the editing commands to the host in place of the store. Each method returns
 * null when the session does not take the command, such as after another workbook opened:
 * the command then applies to the store as without a session.
 */
export interface EditRoute {
  /** Stop retries before this workbook leaves the editor. */
  workbookClosed(): void;
  /** The most ops of one command: `edit` refuses more. */
  readonly maxOps?: number;
  /**
   * Send `ops`, with the options that the store would get, or refuse them. `applied` runs after the
   * store holds them, while the selection of `target` stays, never when they only wait.
   */
  edit(
    target: EditTarget,
    ops: readonly WorkbookOp[],
    options: TransactOptions,
    applied?: () => void
  ): EditResult | null;
  /** Send an undo or a redo, or refuse it. */
  step(target: EditTarget, step: 'undo' | 'redo'): EditResult | null;
  /**
   * The undo and redo steps once the commands that wait for the route land, by which `step`
   * admits a step. The snapshot shows Undo and Redo by it in place of the store's history.
   * Undefined when the route does not hold `store`.
   */
  history?(
    store: WorkbookDocumentStore
  ): { readonly undo: number; readonly redo: number } | undefined;
  /** Whether a save of the store is refused: the host saves a connected workbook. */
  savesInHost(): boolean;
  /** Whether an input waits for its receipt, so the shown formula values can be out of date. */
  waiting(): boolean;
  /** What the waiting commands can write to the worksheet `sheet`, or null when none waits. */
  waitingWrites?(sheet: string): WaitingWrites | null;
  /** The cells of the worksheet `sheet` that the notice of a refused or unknown edit counts. */
  noticed?(sheet: string): readonly GridPoint[];
  /**
   * The next `edit` of `ops` is a clear of the cells `refs` too, also when `ops` leaves out an empty
   * one. Its receipt settles the refused and unknown edits of these cells. A refusal settles nothing.
   */
  alsoClears?(ops: readonly WorkbookOp[], refs: readonly string[]): void;
  /**
   * Whether a step sent now goes to the writer at once and acts on the last change that the editor
   * shows. False offline, while the session connects, while an input waits, and after the session
   * lost its access or its revision. The step can still be admitted then, and wait.
   */
  takesStepNow?(): boolean;
  /**
   * The cells of the shown sheet that a waiting command can change, or null for none. Text that
   * equals the content of any other cell writes nothing (`connected-cells.ts`).
   */
  changes?(target: EditTarget): CellChanges | null;
  /** The results that paint reads for the shown cells, or null. */
  useStoredValues(): boolean;
  /** Return a status key without scanning a worksheet or contacting the writer. */
  notice?(
    sheet: string,
    hasFormulas: boolean
  ): import('./connection/types.ts').ConnectionNotice | undefined;
  /**
   * The user entered the confirmed values of `refs` again, and `changes` holds none of these cells.
   * The refused edits of these cells are settled.
   */
  keepsValues?(sheet: string, refs: readonly string[]): void;
  /** The edits that the writer refused or can have applied, for the status strip. */
  outcomes?(): import('./connected-outcomes.ts').EditOutcomes;
  results(): ConnectedCellResults | null;
  viewport?(sheet: string, panes: import('./connection/viewport.ts').VisiblePanes): void;
}
