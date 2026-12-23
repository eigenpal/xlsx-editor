// The model of the table dialog (`table.filter`): sort the records of the list at the active cell by
// one column, and set, clear, or reapply its filter. The list is a table, or the filter of the
// worksheet (`filtered-list.ts`). DOM-free, so the React and Vue dialogs render one state
// (`TableDialog.view`) and keep no draft of their own.
//
// The store owns every rule. The dialog sends one typed op of the table or of the worksheet filter
// (`store/table-edit/`) for each action, in one transaction and one undo step. A refused op changes
// nothing, and its reason shows.
//
// ECMA-376 Part 1:
// - `x:filters` (`CT_Filters`, 18.3.2.8) holds the texts of a values filter as `x:filter`
//   (`CT_Filter`, 18.3.2.6), and `@blank`. Apply writes exactly the choices that look selected, so
//   equal boxes always give an equal result, whatever the user pressed before.
// - "If a column in the AutoFilter range has no criteria specified, then there is no corresponding
//   filterColumn collection expressed for that column" (`CT_FilterColumn`, 18.3.2.7). So an apply
//   removes the criterion only when every choice is selected. The box for every value also selects
//   the choices that can show no record now. A selection of only the values that can show now is a
//   filter: another column filter can leave out the other values, and they show again when that
//   filter goes.
// - `x:row/@hidden` (`CT_Row`, 18.3.1.73) does not say why a row is hidden. A row that was hidden
//   at open stays hidden after each filter action, and the dialog says how many there are. The
//   list counts the records that a filter of the column can show, and a value with none changes
//   only with the box for every value. An apply that would show no record writes nothing. After a
//   filter or a clear, the live region counts every record that does not show, for any of these
//   reasons.
// - Only the user can show the rows that were hidden at open, and only all of them: the dialog
//   lists the rows, says what the file does not tell, and asks. A clear that would leave a row that
//   the filter seems to explain asks the same question first.
// - A sort of a worksheet filter asks before it moves a record that does not show, also one with a
//   height of 0 (`x:row/@ht`). The question names the rows, and it comes only when nothing else
//   prevents the sort. A sort of a table moves such a record with no question: the dialog says
//   before it how many are hidden, and names the ones with a height of 0.
// - No action of the dialog changes a row height, in a table or in a worksheet list. So the dialog
//   names each record with a height of 0 and says how to show it in the grid, a question offers no
//   way to see it, and the dialog never says that every record shows while there is one.
// - A sort that moves no record keeps the dialog open and says so: the grid shows no change.
//
// Work: the model reads the list when the dialog opens, when the column changes, after its own
// action, and after another change of the workbook. A render, a page, and a check read the kept
// list. The list holds at most the 10,000 distinct texts that the store gives, and a page shows
// `TABLE_DIALOG_PAGE` of them.
//
// No action leaves the active cell in a record that it hid (`cellAfter`).

import {
  xmlPartOf,
  type TableFilterItem,
  type WorkbookDocumentStore,
  type WorkbookOp,
} from '../store/index.ts';
import { MAX_FILTER_ITEMS, MAX_FILTER_RECORDS } from '../store/table-edit/filter.ts';
import { foldText } from '../store/table-edit/filter-criteria.ts';
import type { NumberLocale } from '../cascade/index.ts';
import type { GridPoint } from '../contracts/index.ts';
import { editingOf } from './cell-editing.ts';
import {
  displayName,
  displayText,
  groupDigits,
  refusalText,
  type EditRefusal,
  type EditorTranslate,
} from './cell-input.ts';
import { editorCommand } from './command-boundary.ts';
import type { EditTarget } from './editing-host.ts';
import {
  cellAfter,
  listAt,
  listOps,
  listPartAt,
  readList,
  type FilterProblem,
  type FilteredList,
  type ListColumn,
  type ListFacts,
  type ListOps,
  type SortProblem,
} from './filtered-list.ts';
import { filterHasCriteria } from './table-feedback.ts';
import { toolbarCommandState } from './toolbar-commands.ts';
import type { XlsxEditorInstance } from './xlsx-editor.ts';

/** The values that one page of the dialog shows. */
export const TABLE_DIALOG_PAGE = 50;
/** The characters of a value or a column name that the dialog shows. */
const SHOWN_CHARS = 256;
/** What the live region says after each action, for each kind of list. */
const SAID = {
  table: {
    ascending: 'grid.tableSortedAscending',
    descending: 'grid.tableSortedDescending',
    filtered: 'grid.tableFiltered',
    cleared: 'grid.tableFilterCleared',
    clearedColumn: 'grid.tableColumnCleared',
    shown: 'grid.tableRecordsShown',
    shownFlat: 'grid.tableRecordsShownFlat',
  },
  worksheet: {
    ascending: 'grid.listSortedAscending',
    descending: 'grid.listSortedDescending',
    filtered: 'grid.listFiltered',
    cleared: 'grid.listFilterCleared',
    clearedColumn: 'grid.listColumnCleared',
    shown: 'grid.listRecordsShown',
    shownFlat: 'grid.listRecordsShownFlat',
  },
} as const;

/** The words that name a table, with the ones of a worksheet filter. */
const WORDS = {
  table: {
    shown: 'dialogs.table.shown',
    shownFlat: 'dialogs.table.shownFlat',
    effect: 'dialogs.table.confirm.effect',
    unread: 'dialogs.table.filterReason.unread',
    formula: 'dialogs.table.sortReason.formula',
  },
  worksheet: {
    shown: 'dialogs.table.list.shown',
    shownFlat: 'dialogs.table.list.shownFlat',
    effect: 'dialogs.table.list.effect',
    unread: 'dialogs.table.list.unread',
    formula: 'dialogs.table.list.formula',
  },
} as const;

/**
 * What the confirmation asks: show the hidden records, clear one or every criterion, or sort and
 * move the records that do not show.
 */
type Question = 'show' | 'clearColumn' | 'clearAll' | 'ascending' | 'descending';

/** The state that an adapter reads. A new object after each change. @internal */
export interface TableDialogState {
  /**
   * Why the dialog must close: `applied` after an action, or `lost` when its list, sheet, or
   * workbook no longer shows. Null while it stays open.
   */
  readonly closed: 'applied' | 'lost' | null;
  /** One more for each error, so an equal error is announced again. */
  readonly errorCount: number;
  /** One more for each sort that moved nothing, so an equal notice is announced again. */
  readonly noticeCount: number;
  /**
   * Where the focus goes after the last action: into the confirmation, or to the column list when
   * the control that had the focus is gone.
   */
  readonly focus: 'column' | 'confirm' | null;
  /** One more for each focus request. */
  readonly focusCount: number;
}

/** An open table dialog, for the adapter that renders it. `openTableDialog` makes one. @internal */
export interface TableDialog {
  /** The state now, for a render. */
  readonly state: () => TableDialogState;
  /**
   * Call `listener` after each change; the result stops it. The dialog follows the editor while it
   * has a listener.
   */
  readonly subscribe: (listener: () => void) => () => void;
  /** What the dialog shows, in the words of `t`. */
  view(t: EditorTranslate, locale: NumberLocale): TableDialogView;
  /** Show another column. The checks of the earlier column go. */
  setColumn(id: number): void;
  /** Move one page. It stops at the first and the last page. */
  movePage(step: 1 | -1): void;
  /** Check or clear one text, or with `null` the blank choice. */
  check(text: string | null, on: boolean): void;
  /**
   * Check or clear every choice of the column, on every page, also the ones that can show no
   * record. A press of the box for every value gives `TableDialogView.allNext`.
   */
  checkAll(on: boolean): void;
  /**
   * Order the records by the column. For a worksheet filter, it asks first when a record that does
   * not show would move. When the records have that order, the dialog stays open and says so.
   */
  sort(descending: boolean): void;
  /** Show the records of the checked choices. */
  apply(): void;
  /**
   * Remove the criterion of the column, or with `all` every criterion of the list. It asks first
   * when records stay hidden that the filter seems to hide (`TableDialogView.confirm`).
   */
  clear(all: boolean): void;
  /** Ask to show every hidden record, also the records that were hidden at open. */
  askToShow(): void;
  /**
   * Answer the question: `show` every hidden record, `clear` only the filter, `sort` every record
   * with the ones that do not show, or go `back`.
   */
  answer(choice: 'show' | 'clear' | 'sort' | 'back'): void;
  /** Check every record against the criteria of the list again. */
  reapply(): void;
}

/** Every hidden record shows. `cleared` says that the list had a criterion, which is gone. */
interface Shown {
  readonly shown: true;
  readonly cleared: boolean;
}

/** A sort that moved no record. `stored` says that the table part keeps a new sort order. */
interface InOrder {
  readonly order: 'ascending' | 'descending';
  readonly stored: boolean;
}

/** The full state of the model. */
interface ModelState extends TableDialogState {
  readonly facts: ListFacts;
  readonly page: number;
  readonly notice: 'changed' | 'cleared' | Shown | InOrder | null;
  readonly error: EditRefusal | 'noChoice' | 'noRecord' | null;
  readonly question: Question | null;
}

/** Whether a filter of the column can show no record of a choice: it does not change by itself. */
const isLocked = (entry: { readonly count: number; readonly available?: number }): boolean =>
  entry.available === 0 && entry.count > 0;

/** The records that do not show only because their height is 0, also the ones with no stored row. */
const heightlessOnly = ({ flat, source }: ListFacts): number => flat + source.flatRest;

/** The model behind {@link TableDialog}. */
class TableDialogModel implements TableDialog {
  readonly #editor: XlsxEditorInstance;
  readonly #store: WorkbookDocumentStore;
  readonly #sheetPart: string | undefined;
  /** The part that holds the filter: it identifies the list. */
  readonly #part: string;
  readonly #listeners = new Set<() => void>();
  #off: (() => void) | null = null;
  #revision: number;
  /** An action of this dialog runs: its own store change is no change of the workbook by others. */
  #busy = false;
  /** The checks that the user changed, by folded text, over `#all` or the stored criterion. */
  #checks = new Map<string, boolean>();
  #blank: boolean | undefined;
  #all: boolean | undefined;
  #state: ModelState;

  constructor(editor: XlsxEditorInstance, target: EditTarget, source: FilteredList) {
    this.#editor = editor;
    this.#store = target.store;
    this.#sheetPart = target.entry.partName;
    this.#part = source.partName;
    this.#revision = target.revision;
    const { columns } = source;
    const at = columns.find((c) => c.col === target.selection.active.col) ?? columns[0];
    this.#state = {
      facts: readList(target, source, at?.id ?? 0),
      page: 0,
      closed: null,
      notice: null,
      error: null,
      errorCount: 0,
      noticeCount: 0,
      question: null,
      focus: null,
      focusCount: 0,
    };
  }

  /** The state now, for a render. */
  readonly state = (): ModelState => this.#state;

  /**
   * Call `listener` after each change. The dialog follows the editor while it has a listener, and
   * looks for a missed change when the first one comes.
   */
  readonly subscribe = (listener: () => void): (() => void) => {
    this.#listeners.add(listener);
    if (!this.#off) {
      this.#off = this.#editor.subscribe(() => this.#follow());
      this.#follow();
    }
    return () => {
      this.#listeners.delete(listener);
      if (this.#listeners.size > 0) return;
      this.#off?.();
      this.#off = null;
    };
  };

  view(t: EditorTranslate, locale: NumberLocale): TableDialogView {
    return viewOf(this, t, locale);
  }

  /**
   * Whether the list shows `item` as checked. A criterion that does not evaluate does not say which
   * values it shows, so none is checked: the user selects the values that replace it.
   */
  checked(item: TableFilterItem): boolean {
    return this.#checks.get(foldText(item.text)) ?? this.#all ?? item.shown ?? false;
  }

  /** Whether the blank choice is checked. */
  get blankChecked(): boolean {
    return this.#blank ?? this.#all ?? this.#state.facts.list?.blank.shown ?? false;
  }

  /** Show another column. The checks of the earlier column go. */
  setColumn(id: number): void {
    const target = this.#target();
    if (!target || id === this.#state.facts.column) return;
    const { source } = this.#state.facts;
    if (!source.columns.some((c) => c.id === id)) return;
    this.#resetChecks();
    this.#set({
      facts: readList(target, source, id),
      page: 0,
      error: null,
      notice: null,
      question: null,
    });
  }

  /** Move `step` pages. It stops at the first and the last page. */
  movePage(step: 1 | -1): void {
    const last = Math.max(0, Math.ceil(this.#state.facts.items.length / TABLE_DIALOG_PAGE) - 1);
    const page = Math.min(last, Math.max(0, this.#state.page + step));
    if (page !== this.#state.page) this.#set({ page });
  }

  /** Check or clear one text, or with `null` the blank choice. A locked choice does not change. */
  check(text: string | null, on: boolean): void {
    const { items, list } = this.#state.facts;
    const key = text === null ? null : foldText(text);
    const item = key === null ? list?.blank : items.find((i) => foldText(i.text) === key);
    if (!item || isLocked(item)) return;
    if (text === null) this.#blank = on;
    else this.#checks.set(foldText(text), on);
    this.#set({ error: null });
  }

  /** Check or clear every choice of the column, on every page, also a locked one. */
  checkAll(on: boolean): void {
    this.#checks.clear();
    this.#blank = undefined;
    this.#all = on;
    this.#set({ error: null });
  }

  /** Order the records by the column. */
  sort(descending: boolean): void {
    const { facts } = this.#state;
    if (facts.sortProblem) return;
    // The store gives every other reason first, and none when no record moves. So the question
    // comes only for a sort that the answer lets through.
    if (facts.source.kind === 'worksheet' && facts.hidden + facts.flat > 0) {
      const target = this.#target();
      if (target?.revision === this.#revision) {
        const op = listOps(target.entry.name, facts.source).sort(facts.column, descending, false);
        const tried = this.#store.dryRun([op]);
        if (!tried.ok && tried.rejection.code === 'table-destructive')
          return this.#ask(descending ? 'descending' : 'ascending');
      }
    }
    this.#sort(descending, false);
  }

  #sort(descending: boolean, moveHidden: boolean): void {
    const { source, column } = this.#state.facts;
    this.#run(
      'sort',
      (ops) => ops.sort(column, descending, moveHidden),
      (t) =>
        t(SAID[source.kind][descending ? 'descending' : 'ascending'], {
          table: displayName(source.name),
          column: this.#columnName(),
        }),
      descending ? 'descending' : 'ascending'
    );
  }

  /**
   * Show the records of the checked choices. Only the state of the choices decides what happens,
   * never the presses that gave it. With every choice checked, the criterion of the column goes.
   * With the choices of the stored criterion, the dialog closes and writes nothing. Any other
   * selection is the new criterion, also when it hides no more records now: a clear of another
   * column filter keeps it. A selection that would show no record is refused, and the dialog stays
   * open.
   */
  apply(): void {
    const { facts } = this.#state;
    const { list, items, column } = facts;
    if (facts.filterProblem || !list) return;
    const checked = items.filter((item) => this.checked(item));
    const blanks = list.blank.count > 0;
    const blankOn = blanks && this.blankChecked;
    const on = checked.length + +blankOn;
    if (on > 0 && on === items.length + +blanks) {
      if (facts.filtered.has(column)) return this.clear(false);
      return this.#set({ closed: 'applied' });
    }
    if (
      list.criterion !== 'unsupported' &&
      items.every((item) => this.checked(item) === item.shown) &&
      (!blanks || blankOn === list.blank.shown)
    )
      return this.#set({ closed: 'applied' });
    if (on === 0) return this.#fail('noChoice');
    const visible = (entry: { readonly count: number; readonly available?: number }) =>
      entry.available ?? entry.count;
    const shows = checked.reduce((sum, item) => sum + visible(item), 0);
    if (shows + (blankOn ? visible(list.blank) : 0) === 0) return this.#fail('noRecord');
    const values = checked.map((item) => item.text);
    // No blank choice shows for a column with no blank: the stored flag stays as it is.
    const blank = blanks ? blankOn : list.criterion === 'values' && list.blank.shown === true;
    this.#run(
      'filter',
      (ops) => ops.set(column, values, blank),
      (t) => this.#counts('filtered', t)
    );
  }

  /** Remove the criterion of the column, or with `all` every criterion of the list. */
  clear(all: boolean): void {
    const { facts } = this.#state;
    if (!(all ? filterHasCriteria(facts.source.filter) : facts.filtered.has(facts.column))) return;
    // A record that was hidden at open and that fails a criterion looks like a record that the
    // filter hides, and it stays hidden. The user must know that before the criterion goes.
    if (facts.stored > (facts.evaluates ? facts.unexplained : 0))
      return this.#ask(all ? 'clearAll' : 'clearColumn');
    this.#clear(all);
  }

  /** Ask to show every hidden record. */
  askToShow(): void {
    if (this.#state.facts.stored > 0) this.#ask('show');
  }

  /** Answer the open question. */
  answer(choice: 'show' | 'clear' | 'sort' | 'back'): void {
    const { question } = this.#state;
    if (!question) return;
    if (choice === 'back') return this.#focus('column', { question: null, error: null });
    const sorts = question === 'ascending' || question === 'descending';
    if (choice === 'sort') {
      if (sorts) this.#sort(question === 'descending', true);
      return;
    }
    if (sorts) return;
    if (choice === 'clear') {
      if (question !== 'show') this.#clear(question === 'clearAll');
      return;
    }
    const cleared = filterHasCriteria(this.#state.facts.source.filter);
    this.#run(
      'filter',
      (ops) => ops.show(),
      (t) => {
        const { facts } = this.#state;
        const said = SAID[facts.source.kind];
        const flat = heightlessOnly(facts);
        return flat > 0
          ? t(said.shownFlat, { count: flat, filters: +cleared })
          : t(said.shown, { count: facts.records, filters: +cleared });
      },
      { shown: true, cleared }
    );
  }

  #ask(question: Question): void {
    this.#focus('confirm', { question, error: null, notice: null });
  }

  #clear(all: boolean): void {
    const { facts } = this.#state;
    this.#run(
      'filter',
      (ops) => ops.clear(all ? undefined : facts.column),
      (t) => this.#counts('cleared', t),
      'cleared'
    );
  }

  /** Check every record against the criteria of the list again. */
  reapply(): void {
    const { facts } = this.#state;
    if (!filterHasCriteria(facts.source.filter) || !facts.evaluates) return;
    this.#run(
      'filter',
      (ops) => ops.reapply(),
      (t) => this.#counts('filtered', t)
    );
  }

  #columnName(): string {
    const { source, column } = this.#state.facts;
    const at = source.columns.find((c) => c.id === column);
    return displayName(at?.name || (at?.letters ?? ''));
  }

  /** What a filter action did, and then the records that do not show, or that every record shows. */
  #counts(what: 'filtered' | 'cleared', t: EditorTranslate): string {
    const { facts } = this.#state;
    const { source, records: count, filtered } = facts;
    const hidden = facts.hidden + heightlessOnly(facts);
    const said = SAID[source.kind];
    // A clear of one column leaves the filters of the other columns.
    const done =
      what === 'cleared' && filtered.size > 0
        ? t(said.clearedColumn, { column: this.#columnName(), others: filtered.size })
        : t(said[what]);
    const records = hidden > 0 ? 'grid.recordsNotShown' : 'grid.recordsAllShown';
    return `${done} ${t(records, { hidden, count })}`;
  }

  /** The workbook and the sheet of the dialog, while its list still holds the active cell. */
  #target(): EditTarget | null {
    const target = editingOf(this.#editor)?.target;
    if (!target || target.store !== this.#store || target.entry.partName !== this.#sheetPart)
      return null;
    if (!toolbarCommandState(this.#editor.snapshot(), 'table.filter').enabled) return null;
    return listPartAt(target) === this.#part ? target : null;
  }

  /** The editor changed: close without a list, and read a changed workbook again. */
  #follow(): void {
    if (this.#busy || this.#state.closed) return;
    const target = this.#target();
    if (!target) return this.#set({ closed: 'lost' });
    if (target.revision === this.#revision) return;
    this.#reload(target, 'changed');
  }

  /**
   * Read the list at the revision of `target`. The checks were for the earlier list, so they go,
   * with the page. With `keep`, no cell changed, and both stay.
   */
  #reload(target: EditTarget, notice: ModelState['notice'], keep = false): void {
    const source = listAt(target);
    if (!source) return this.#set({ closed: 'lost' });
    this.#revision = target.revision;
    if (!keep) this.#resetChecks();
    const { column } = this.#state.facts;
    const { columns } = source;
    const kept = columns.some((c) => c.id === column) ? column : (columns[0]?.id ?? 0);
    // The new facts can remove the control that has the focus.
    this.#focus('column', {
      facts: readList(target, source, kept),
      page: keep ? this.#state.page : 0,
      error: null,
      notice,
      question: null,
    });
  }

  #resetChecks(): void {
    this.#checks.clear();
    this.#blank = undefined;
    this.#all = undefined;
  }

  /**
   * Run one op of the list as one command of the editor, at the revision that the dialog read. Then
   * select one cell that shows (`cellAfter`) and say what changed. With `stay`, the dialog stays open
   * with that notice: `cleared` only while records stay hidden for a reason that the file does not
   * give, and `Shown` always, so the user can filter again. With an order, it stays open when the
   * sort moved no record, with the checks of the filter as they were.
   */
  #run(
    command: 'sort' | 'filter',
    op: (ops: ListOps) => WorkbookOp,
    said: (t: EditorTranslate) => string,
    stay?: 'cleared' | Shown | InOrder['order']
  ): void {
    const editing = editingOf(this.#editor);
    const target = this.#target();
    if (!editing || !target) return this.#set({ closed: 'lost' });
    const { source, column } = this.#state.facts;
    const sheet = target.entry.name;
    let cell: GridPoint = target.selection.active;
    const place = (after: EditTarget['pkg']) => {
      cell = cellAfter(after, this.#sheetPart, source, column, cell);
      return cell;
    };
    const order = stay === 'ascending' || stay === 'descending' ? stay : null;
    const { revision } = this.#store;
    // A move of a record always writes the worksheet part, and a new sort state of a table does not.
    const records = xmlPartOf(target.pkg, this.#sheetPart);
    this.#busy = true;
    try {
      editorCommand(this.#editor, () => {
        const done = editing.run(
          [op(listOps(sheet, source))],
          {
            sheet,
            after: () => null,
            afterIn: (after) => {
              const at = place(after);
              const range = [at.row, at.col, at.row, at.col] as const;
              return { sheet, range, active: at, anchor: at, focus: at };
            },
          },
          command,
          // The list and its checks hold for one revision only.
          (now) =>
            now.store === this.#store && now.revision === this.#revision
              ? null
              : { code: 'stale-revision' }
        );
        if (!done.ok) return this.#fail(done.refusal);
        // An op that changed nothing placed no cell.
        this.#editor.select(place(target.store.package));
        const after = this.#target();
        if (!after) return this.#set({ closed: 'lost' });
        if (order && xmlPartOf(after.pkg, this.#sheetPart) === records) {
          const stored = after.revision !== revision;
          if (stored) this.#reload(after, null, true);
          const noticeCount = this.#state.noticeCount + 1;
          return this.#set({ error: null, notice: { order, stored }, noticeCount });
        }
        this.#reload(after, null);
        editing.say(said);
        if (typeof stay === 'object' || (stay === 'cleared' && this.#state.facts.stored > 0))
          this.#set({ notice: stay });
        else this.#set({ closed: 'applied' });
      });
    } finally {
      this.#busy = false;
    }
  }

  /** Change the state and move the focus. */
  #focus(focus: 'column' | 'confirm', patch: Partial<ModelState>): void {
    this.#set({ ...patch, focus, focusCount: this.#state.focusCount + 1 });
  }

  #fail(error: Exclude<ModelState['error'], null>): void {
    this.#set({ error, errorCount: this.#state.errorCount + 1, notice: null });
  }

  #set(patch: Partial<ModelState>): void {
    this.#state = { ...this.#state, ...patch };
    for (const listener of [...this.#listeners]) listener();
  }
}

/**
 * Open the model of the table dialog on the table at the active cell, or on the worksheet filter
 * whose range holds it. An open cell edit commits
 * first. Null when the `table.filter` slot is disabled (`toolbarCommandState`) or the commit is
 * refused: the slot and the snapshot give the reason. Call it in the event handler that opens the
 * dialog, not during a render. @internal
 */
export function openTableDialog(editor: XlsxEditorInstance): TableDialog | null {
  const editing = editingOf(editor);
  const enabled = () => toolbarCommandState(editor.snapshot(), 'table.filter').enabled;
  if (!editing?.target || !enabled() || !editing.commitOpenEdit().ok || !enabled()) return null;
  const target = editing.target;
  const source = target ? listAt(target) : undefined;
  return target && source ? new TableDialogModel(editor, target, source) : null;
}

/** One choice of the value list. `text` is null for the blank choice. @internal */
export interface TableDialogChoice {
  readonly text: string | null;
  readonly label: string;
  readonly count: string;
  readonly checked: boolean;
  /** Whether only the box for every value changes the choice, because no record of it can show. */
  readonly locked: boolean;
}

/** The question before records show that were hidden at open, or before they move. @internal */
export interface TableDialogConfirm {
  readonly title: string;
  /** What the user must know, one sentence or more in each line. */
  readonly lines: readonly string[];
  /** The answer that shows every hidden record, or null when a sort is asked. */
  readonly show: string | null;
  /** The answer that clears only the filter, or null when no clear is asked. */
  readonly clear: string | null;
  /** The answer that sorts, or null when no sort is asked. */
  readonly sort: string | null;
  readonly back: string;
}

/** The words and the control states of a table dialog. @internal */
export interface TableDialogView {
  readonly title: string;
  /** The rows of a worksheet list, and the row below it that holds a value. Null for a table. */
  readonly rangeNote: string | null;
  /** Why records can stay hidden, or null. */
  readonly hiddenNote: string | null;
  readonly columns: readonly { readonly id: number; readonly label: string }[];
  readonly column: number;
  /** Why the sort buttons are off, or null. */
  readonly sortReason: string | null;
  /** What the user must know before a sort by the column, or null. */
  readonly sortNote: string | null;
  /** Why the column takes no filter, or null: then the list shows. */
  readonly filterReason: string | null;
  /** What the user must know before a filter of the column changes, or null. */
  readonly filterNote: string | null;
  /** The state of every choice on every page, also of the ones that cannot change. */
  readonly all: 'checked' | 'mixed' | 'unchecked';
  /** What a press of the box for every value asks for: check the choices, or clear them. */
  readonly allNext: boolean;
  /** Whether no choice can change by itself. Then the box for every value is off too. */
  readonly allLocked: boolean;
  /** Changes with the column and the page, so a new list starts at its top. */
  readonly listKey: string;
  readonly choices: readonly TableDialogChoice[];
  /** The shown part of the list, when it has more than one page. */
  readonly paging: {
    readonly text: string;
    readonly previous: boolean;
    readonly next: boolean;
  } | null;
  readonly canClearColumn: boolean;
  readonly canClearAll: boolean;
  readonly canReapply: boolean;
  readonly canApply: boolean;
  /** The label of the action that asks to show the hidden records, or null with none. */
  readonly showHidden: string | null;
  /** The open question. It takes the place of the sort and the filter. */
  readonly confirm: TableDialogConfirm | null;
  readonly status: string | null;
  readonly error: string | null;
}

/** File text for a list: on one line, and with quotation marks when it holds only spaces. */
function shownText(text: string): string {
  const plain = displayText(text, SHOWN_CHARS);
  return plain.trim() === '' ? `“${plain}”` : plain;
}

/** The name of a column in the list of columns. */
function columnText({ name, letters }: ListColumn, t: EditorTranslate): string {
  if (letters === undefined) return shownText(name);
  return name === ''
    ? t('dialogs.table.list.column', { letters })
    : t('dialogs.table.list.repeated', { name: shownText(name), letters });
}

/** What `dialog` shows, in the words of `t`. */
function viewOf(
  dialog: TableDialogModel,
  t: EditorTranslate,
  locale: NumberLocale
): TableDialogView {
  const { facts, page, notice, error, question } = dialog.state();
  const { source, list, items, filterProblem, sortProblem } = facts;
  const words = WORDS[source.kind];
  const filtered = filterHasCriteria(source.filter);
  const number = (n: number) => groupDigits(n, locale);
  const count = ({ count: n, available }: { count: number; available?: number }) =>
    available === undefined || available === n
      ? t('dialogs.table.records', { count: n })
      : t('dialogs.table.recordsShown', { available, count: n });
  const reason = (key: string, cell?: string) =>
    t(key, {
      cell: displayName(cell ?? ''),
      records: number(MAX_FILTER_RECORDS),
      values: number(MAX_FILTER_ITEMS),
    });
  const sortReason = (p: SortProblem) =>
    reason(
      p.kind === 'formula' || p.kind === 'unread' ? words[p.kind] : `dialogs.table.list.${p.kind}`,
      p.cell
    );
  const filterReason = (p: FilterProblem) =>
    reason(p.kind === 'unread' ? words.unread : `dialogs.table.filterReason.${p.kind}`, p.cell);
  const blanks = (list?.blank.count ?? 0) > 0;
  const total = items.length + +blanks;
  const on = items.filter((item) => dialog.checked(item)).length + +(blanks && dialog.blankChecked);
  const partial = [...items, ...(blanks ? [list!.blank] : [])].some(
    (entry) => (entry.available ?? entry.count) < entry.count
  );
  const notes = [
    ...(list?.criterion === 'unsupported' ? [t('dialogs.table.replaces')] : []),
    ...(partial ? [t('dialogs.table.partial')] : []),
  ];
  const first = page * TABLE_DIALOG_PAGE;
  const shown = items.slice(first, first + TABLE_DIALOG_PAGE);
  return {
    title: t('dialogs.table.title', { table: displayName(source.name) }),
    rangeNote: rangeText(source, t),
    // An open question gives the same facts in full.
    hiddenNote: question ? null : hiddenText(facts, t),
    columns: source.columns.map((c) => {
      const name = columnText(c, t);
      return {
        id: c.id,
        label: facts.filtered.has(c.id) ? t('dialogs.table.columnFiltered', { name }) : name,
      };
    }),
    column: facts.column,
    sortReason: sortProblem ? sortReason(sortProblem) : null,
    sortNote:
      !sortProblem && facts.textCell !== null
        ? t('dialogs.table.textCell', { cell: displayName(facts.textCell) })
        : null,
    filterReason: filterProblem ? filterReason(filterProblem) : null,
    filterNote: !filterProblem && notes.length > 0 ? notes.join(' ') : null,
    all: on === 0 ? 'unchecked' : on === total ? 'checked' : 'mixed',
    allNext: on < total,
    allLocked: items.every(isLocked) && (!blanks || isLocked(list!.blank)),
    listKey: `${facts.column}:${page}`,
    choices: [
      ...(blanks
        ? [
            {
              text: null,
              label: t('dialogs.table.blank'),
              count: count(list!.blank),
              checked: dialog.blankChecked,
              locked: isLocked(list!.blank),
            },
          ]
        : []),
      ...shown.map((item) => ({
        text: item.text,
        label: shownText(item.text),
        count: count(item),
        checked: dialog.checked(item),
        locked: isLocked(item),
      })),
    ],
    paging:
      items.length > TABLE_DIALOG_PAGE
        ? {
            text: t('dialogs.table.page', {
              first: number(first + 1),
              last: number(first + shown.length),
              total: number(items.length),
            }),
            previous: page > 0,
            next: first + TABLE_DIALOG_PAGE < items.length,
          }
        : null,
    canClearColumn: facts.filtered.has(facts.column),
    canClearAll: filtered,
    canReapply: filtered && facts.evaluates,
    canApply: !filterProblem && list !== null && question === null,
    showHidden: facts.stored > 0 ? t('dialogs.table.showHidden') : null,
    confirm: question ? confirmOf(facts, question, t) : null,
    status: noticeText(facts, notice, t),
    error:
      error === null
        ? null
        : typeof error === 'string'
          ? t(`dialogs.table.${error}`)
          : refusalText(error, t, locale),
  };
}

/** What the last action did, when it left the dialog open, or null. */
function noticeText(
  facts: ListFacts,
  notice: ModelState['notice'],
  t: EditorTranslate
): string | null {
  if (notice === null) return null;
  const { source, column } = facts;
  if (notice === 'cleared' && facts.filtered.size > 0)
    return t('dialogs.table.clearedColumn', { others: facts.filtered.size });
  if (typeof notice === 'string') return t(`dialogs.table.${notice}`);
  if ('shown' in notice)
    return t(WORDS[source.kind][heightlessOnly(facts) > 0 ? 'shownFlat' : 'shown'], {
      filters: +notice.cleared,
    });
  const at = source.columns.find((c) => c.id === column);
  const name = at ? columnText(at, t) : '';
  const order = t(`dialogs.table.inOrder.${notice.order}`, { column: name });
  return `${order} ${t(`dialogs.table.inOrder.${notice.stored ? 'stored' : 'unchanged'}`)}`;
}

/** Where the records of a worksheet list are. A table has its own bounds in the grid. */
function rangeText({ kind, dataRows, below }: FilteredList, t: EditorTranslate): string | null {
  if (kind === 'table' || !dataRows) return null;
  // A sheet row number has no digit groups, as in the row headings.
  const [first, last] = [`${dataRows[0] + 1}`, `${dataRows[1] + 1}`];
  const range = t('dialogs.table.list.range', { first, last, header: `${dataRows[0]}` });
  if (below === undefined) return range;
  return `${range} ${t('dialogs.table.list.below', { row: `${below + 1}` })}`;
}

/** Why records do not show, or null. */
function hiddenText(facts: ListFacts, t: EditorTranslate): string | null {
  const { source, stored, hidden, flat, flatRanges, flatListed, records } = facts;
  const both = facts.heightless - flat;
  const texts = [
    ...(stored > 0
      ? [t('dialogs.table.stored', { count: stored })]
      : hidden > 0
        ? [t('dialogs.table.hidden', { hidden, count: records })]
        : []),
    // The hidden flag and the height are two reasons, so a clear or a show is only the first step.
    ...(both > 0
      ? [
          t('dialogs.table.flatHidden', {
            count: both,
            rows: rowsText(facts.flatHiddenRanges, both - facts.flatHiddenListed, t),
          }),
        ]
      : []),
    ...(flat > 0
      ? [
          t('dialogs.table.flat', {
            count: flat,
            rows: rowsText(flatRanges, flat - flatListed, t),
          }),
        ]
      : []),
    ...(source.flatRest > 0 ? [t('dialogs.table.flatRest', { count: source.flatRest })] : []),
  ];
  return texts.length > 0 ? texts.join(' ') : null;
}

/** The rows of a question: the first ranges, and the number of the other rows. */
function rowsText(
  ranges: readonly (readonly [number, number])[],
  more: number,
  t: EditorTranslate
): string {
  const rows = ranges.map(([a, b]) => (a === b ? `${a}` : `${a}–${b}`)).join(', ');
  return more > 0 ? t('dialogs.table.confirm.more', { rows, count: more }) : rows;
}

/** The words of a question: the rows, what the file does not say, and what each answer does. */
function confirmOf(facts: ListFacts, question: Question, t: EditorTranslate): TableDialogConfirm {
  const { source, stored, storedRanges, storedListed, unexplained } = facts;
  const back = t('dialogs.table.confirm.back');
  // No action of the dialog changes a row height, so no answer shows these records.
  const flat = facts.heightless;
  const flatLine = flat > 0 ? [t('dialogs.table.confirm.flat', { count: flat })] : [];
  if (question === 'ascending' || question === 'descending') {
    const count = facts.hidden + facts.flat;
    const rows = rowsText(facts.unseenRanges, count - facts.unseenListed, t);
    return {
      title: t('dialogs.table.confirm.sortTitle'),
      lines: [
        t('dialogs.table.confirm.unseen', { count, rows }),
        t('dialogs.table.confirm.moves', { count }),
        ...flatLine,
        // Only a record that the dialog can show is a reason to go back.
        t(
          flat === 0
            ? 'dialogs.table.confirm.order'
            : flat < count
              ? 'dialogs.table.confirm.orderOther'
              : 'dialogs.table.confirm.undo',
          { count: count - flat }
        ),
      ],
      show: null,
      clear: null,
      sort: t(`dialogs.table.confirm.${question}`),
      back,
    };
  }
  const rows = rowsText(storedRanges, stored - storedListed, t);
  const filtered = filterHasCriteria(source.filter);
  const clears = question !== 'show';
  return {
    title: t(`dialogs.table.confirm.${clears ? 'clearTitle' : 'showTitle'}`),
    lines: [
      t('dialogs.table.confirm.stored', { count: stored, rows }),
      t('dialogs.table.confirm.unknown', { count: stored }),
      ...(filtered && facts.evaluates && unexplained > 0
        ? [t('dialogs.table.confirm.unexplained', { count: unexplained })]
        : []),
      t(WORDS[source.kind].effect, { filters: +filtered }),
      ...flatLine,
      ...(clears ? [t('dialogs.table.confirm.keep', { count: stored })] : []),
    ],
    show: t('dialogs.table.confirm.show'),
    clear: clears ? t('dialogs.table.confirm.clear') : null,
    sort: null,
    back,
  };
}
