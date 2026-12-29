// The adapter-neutral part of the status chrome: the snapshot slices that the zoom control, the
// status strip, the formula bar, and the sheet tabs render, and the texts of a failed open and
// of the parts past a limit. Moved from the React adapter's `chrome.tsx`, so the React and Vue
// adapters render the same slices and say the same words. Adapter support, not a stable API.

import { displayName, groupDigits, refusalText, type EditorTranslate } from './cell-input.ts';
import type { ChromeSlotId } from './chrome-controls.ts';
import { outcomeText } from './connected-outcomes.ts';
import type { EditorFailure, EditorSnapshot, PartPastLimit } from './editor-model.ts';
import {
  disabledReasonText,
  toolbarCommandState,
  toolbarRowsState,
  type ToolbarHost,
} from './toolbar-commands.ts';
import { pasteBelowTableText } from './paste-below-table.ts';
import { formulaReplacementText } from './formula-replacement.ts';
import { pivotNoticeText } from './pivot-feedback.ts';
import { totalText } from './selection-totals.ts';
import { textEntryNoticeText } from './text-entries.ts';
import { filterNoticeText } from './table-feedback.ts';

/** Whether two slices hold the same values, key by key. @internal */
export function sameSlice<T extends object>(a: T, b: T): boolean {
  for (const k of Object.keys(a) as (keyof T)[]) if (!Object.is(a[k], b[k])) return false;
  return true;
}

/** The part of the snapshot that the zoom control renders. @internal */
export const zoomSlice = (s: EditorSnapshot) => ({ status: s.status, zoom: s.zoom });

/** The part of the snapshot that the status strip and the status message render. @internal */
export const statusSlice = (s: EditorSnapshot) => ({
  status: s.status,
  failure: s.failure?.code,
  failureLimit: s.failure?.limit,
  failurePart: s.failure?.part,
  partsPastLimit: s.partsPastLimit,
  refusal: s.refusal,
  editDropped: s.editDropped,
  numberLocale: s.numberLocale,
  stale: s.stale,
  resultsWithheld: s.resultsWithheld,
  connectionNotice: s.connectionNotice,
  // One object for each outcome, so it changes only with its text.
  refusedEdits: s.editOutcomes?.refused ?? null,
  unknownEdits: s.editOutcomes?.unknown ?? null,
  // One object for each paste, so it changes only with the notice.
  pasteBelowTable: s.pasteBelowTable,
  // One object until the next change or entry.
  textEntry: s.textEntry,
  // The fields of the pivot table notice, so an equal notice in a new object changes nothing.
  pivotKind: s.pivotNotice?.kind ?? null,
  pivotName: s.pivotNotice?.name ?? '',
  pivotSheet: s.pivotNotice?.sheet ?? '',
  pivotCount: s.pivotNotice?.count ?? 0,
  pivotReason: s.pivotNotice?.reason ?? null,
  pivotOtherStale: s.pivotNotice?.otherStale ?? 0,
  // The fields of the replaced formulas, for the same reason.
  replacedCount: s.formulaReplacement?.count ?? 0,
  replacedRef: s.formulaReplacement?.ref ?? '',
  replacedColumn: s.formulaReplacement?.column ?? '',
  replacedCanUndo: s.formulaReplacement?.canUndo ?? false,
  // The fields of the filter notice, for the same reason.
  filterTable: s.filterNotice?.table ?? '',
  filterTables: s.filterNotice?.tables ?? 0,
  filterWorksheet: s.filterNotice?.worksheet ?? false,
  filterHiddenTable: s.filterNotice?.hiddenTable ?? '',
  filterHiddenTables: s.filterNotice?.hiddenTables ?? 0,
  filterHiddenWorksheet: s.filterNotice?.hiddenWorksheet ?? false,
  protected: s.protection !== null,
  conditionalHidden: s.conditionalHidden,
});

/**
 * The part of the snapshot that the selection totals render. The typed text of an open cell edit
 * can change them, so none show until it commits. The part mounts while a workbook is ready.
 * @internal
 */
export const selectionTotalsSlice = (s: EditorSnapshot) => ({
  ready: s.status === 'ready',
  totals: s.status === 'ready' && !s.editChanged ? (s.selectionTotals ?? null) : null,
  numberLocale: s.numberLocale,
});

/**
 * What `SelectionTotals` shows: the three totals and what they count, the reason that they are
 * withheld, or nothing. @internal
 */
export interface SelectionTotalsView {
  readonly items: readonly {
    readonly id: 'sum' | 'average' | 'count';
    readonly label: string;
    readonly value: string;
  }[];
  readonly message: string | null;
  /**
   * What the mark of an approximate total means, and to check the amounts. It is visible text, not
   * a tooltip, so a touch, a keyboard, and a screen reader user get it with no action.
   */
  readonly note: string | null;
  /** The tooltip: what the totals count. */
  readonly hint: string | null;
}

const NO_TOTALS_VIEW: SelectionTotalsView = { items: [], message: null, note: null, hint: null };

/** The words of the selection totals of `slice` (`selectionTotalsSlice`). @internal */
export function selectionTotalsView(
  slice: ReturnType<typeof selectionTotalsSlice>,
  t: EditorTranslate
): SelectionTotalsView {
  const { totals, numberLocale } = slice;
  if (!totals) return NO_TOTALS_VIEW;
  if (totals.kind === 'withheld') {
    return { ...NO_TOTALS_VIEW, message: t(`selectionTotals.withheld.${totals.reason}`) };
  }
  const { sum, average, count, places, percent, approximate } = totals;
  // The mark is text, not a style, so a screen reader and a copy have it too.
  const marked = (value: string) =>
    approximate ? t('selectionTotals.approximate', { value }) : value;
  return {
    items: [
      {
        id: 'sum',
        label: t('selectionTotals.sum'),
        value: marked(totalText(sum, places, percent, numberLocale)),
      },
      {
        id: 'average',
        label: t('selectionTotals.average'),
        // Two more places than the numbers: enough to tell two averages apart.
        value: marked(totalText(average, places + 2, percent, numberLocale)),
      },
      {
        id: 'count',
        label: t('selectionTotals.count'),
        value: groupDigits(count, numberLocale),
      },
    ],
    message: null,
    note: approximate ? t('selectionTotals.approximateNote') : null,
    hint: t('selectionTotals.hint'),
  };
}

/** The open formula takes cells of the shown sheet, which is not its own. */
const showsOtherSheet = (s: EditorSnapshot): boolean =>
  s.editSheet !== null && s.editSheet !== s.activeSheet;

/**
 * The part of the snapshot that the formula bar renders. The name box shows the selected range,
 * or the active cell of a selection of several ranges. While the open formula shows another sheet
 * than its own, the name box shows the edited cell, which the content field edits, and `editedSheet`
 * is the name of its sheet. Otherwise `editedSheet` is null. @internal
 */
export const formulaSlice = (s: EditorSnapshot) => ({
  status: s.status,
  ref: showsOtherSheet(s)
    ? s.editRef
    : (s.selection?.ranges?.length ?? 0) > 1
      ? (s.activeCell?.ref ?? null)
      : s.selectionRef,
  editedSheet: showsOtherSheet(s) ? (s.sheets[s.editSheet!]?.name ?? null) : null,
  text: s.editText ?? s.activeCell?.content ?? '',
  editing: s.editing,
  view: s.mode === 'view',
  refusal: s.refusal,
  numberLocale: s.numberLocale,
});

/** The part of the snapshot that the sheet tabs render. @internal */
export const tabsSlice = (s: EditorSnapshot) => ({
  status: s.status,
  sheets: s.sheets,
  activeSheet: s.activeSheet,
  // The sheet of an open formula that takes cells of the shown sheet, or null.
  formulaSheet: showsOtherSheet(s) ? s.editSheet : null,
  refusal: s.refusal,
  numberLocale: s.numberLocale,
  mode: s.mode,
  workbookProtection: s.workbookProtection,
  sheetEditRefusal: s.sheetEditRefusal,
});

/** The text of each limit of the read, as `docs/site/content/workbook-limits.mdx` gives it. */
const LIMIT_KEYS = {
  'zip.maxEntries': 'status.limits.zipMaxEntries',
  'zip.maxTotalBytes': 'status.limits.zipMaxTotalBytes',
  'zip.maxRatio': 'status.limits.zipMaxRatio',
  'xml.maxBytes': 'status.limits.xmlMaxBytes',
  'xml.maxElements': 'status.limits.xmlMaxElements',
  'xml.maxDepth': 'status.limits.xmlMaxDepth',
  'workbook.maxSheetNameLength': 'status.limits.workbookMaxSheetNameLength',
} as const satisfies Record<NonNullable<EditorFailure['limit']>, string>;

/** The notice of a part past a limit, by what the workbook shows without it. */
const PAST_LIMIT_KEYS = {
  styles: 'status.pastLimit.styles',
  theme: 'status.pastLimit.theme',
  drawing: 'status.pastLimit.drawing',
  relationships: 'status.pastLimit.relationships',
  other: 'status.pastLimit.other',
} as const satisfies Record<PartPastLimit['kind'], string>;

/**
 * The limits that a smaller copy of the file can pass. A smaller copy does not help with a
 * compression ratio or with nested levels, so the message gives no next step for them.
 */
const SMALLER_COPY_HELPS: ReadonlySet<NonNullable<EditorFailure['limit']>> = new Set([
  'zip.maxEntries',
  'zip.maxTotalBytes',
  'xml.maxBytes',
  'xml.maxElements',
]);

/**
 * The message of a load that failed with the code `package`. A file past a limit is too large
 * to open, as DOCX Editor says it, and the message names the part and the limit. @internal
 */
export function packageFailureText(
  failure: Pick<EditorFailure, 'limit' | 'part'>,
  t: EditorTranslate
): string {
  if (!failure.limit) return t('status.failed.package');
  const limit = t(LIMIT_KEYS[failure.limit]);
  const text = failure.part
    ? t('status.failed.tooLargePart', { part: displayName(failure.part), limit })
    : t('status.failed.tooLarge', { limit });
  return SMALLER_COPY_HELPS.has(failure.limit) ? `${text} ${t('status.failed.smallerCopy')}` : text;
}

/**
 * The notice for the parts that stay as bytes past a limit: the first part, and a count of the
 * others. @internal
 */
export function pastLimitText(parts: readonly PartPastLimit[], t: EditorTranslate): string {
  const [first, ...others] = parts;
  if (!first) return '';
  const text = t(PAST_LIMIT_KEYS[first.kind], { part: displayName(first.part) });
  return others.length > 0
    ? `${text} ${t('status.pastLimit.more', { count: others.length })}`
    : text;
}

/** What the grid measures after it attaches. @internal */
export interface GridSetupFacts {
  /** The computed `overflow-y` of the grid scroller. */
  readonly overflowY: string;
}

/**
 * The setup mistake that the facts show, or `null`. An empty `overflowY` means that the host
 * computes no styles, so it shows no mistake. `part` and `stylesheet` name the grid part and the
 * stylesheet of the adapter that asks. @internal
 */
export function gridSetupProblem(
  { overflowY }: GridSetupFacts,
  part = 'XlsxEditor.Content',
  stylesheet = '@xlsx-editor.dev/react/styles.css'
): string | null {
  if (overflowY === '' || overflowY === 'auto' || overflowY === 'scroll') return null;
  return `${part}: the grid has no editor styles. Import ${stylesheet} once.`;
}

/**
 * Warn in development, once the document has loaded, when the grid in `element` has no editor
 * styles (`gridSetupProblem`). A stylesheet that loads late gives no warning. Returns the
 * cancel function. @internal
 */
export function watchGridSetup(element: HTMLElement, part: string, stylesheet: string): () => void {
  const view = element.ownerDocument.defaultView;
  if (!view) return () => {};
  let frame = 0;
  const check = () => {
    frame = view.requestAnimationFrame(() => {
      const scroller = element.querySelector<HTMLElement>('.xlsx-scroller');
      if (!scroller) return;
      const problem = gridSetupProblem(
        { overflowY: view.getComputedStyle(scroller).overflowY },
        part,
        stylesheet
      );
      if (problem) console.warn(problem);
    });
  };
  if (element.ownerDocument.readyState === 'complete') check();
  else view.addEventListener('load', check, { once: true });
  return () => {
    view.removeEventListener('load', check);
    view.cancelAnimationFrame(frame);
  };
}

/** The state of one chrome slot that `useEditorCommand` shows, with its words translated. @internal */
export interface EditorCommandSlice {
  readonly active: boolean;
  readonly enabled: boolean;
  readonly disabledReason: string | null;
  readonly hint: string | null;
  readonly value: string | null;
}

/**
 * The state of `slot` in `snapshot` (`toolbarCommandState`), with the disabled reason and the
 * hint of an enabled command translated. @internal
 */
export function editorCommandSlice(
  snapshot: EditorSnapshot,
  slot: ChromeSlotId,
  host: ToolbarHost,
  t: EditorTranslate
): EditorCommandSlice {
  const state = toolbarCommandState(snapshot, slot, host);
  const reason = state.disabledReason;
  return {
    active: state.active,
    enabled: state.enabled,
    disabledReason: reason ? disabledReasonText(reason, t) : null,
    hint: !reason && state.hint ? t(state.hint.key) : null,
    value: state.value ?? null,
  };
}

/**
 * The state of a control that opens the rows `slots` (`toolbarRowsState`), with the disabled
 * reason translated. @internal
 */
export function editorRowsSlice(
  snapshot: EditorSnapshot,
  slots: readonly ChromeSlotId[],
  host: ToolbarHost,
  t: EditorTranslate
): { readonly enabled: boolean; readonly disabledReason: string | null } {
  const state = toolbarRowsState(snapshot, slots, host);
  const reason = state.disabledReason;
  return { enabled: state.enabled, disabledReason: reason ? disabledReasonText(reason, t) : null };
}

/** Whether two slot states show the same thing. @internal */
export function sameEditorCommandSlice(a: EditorCommandSlice, b: EditorCommandSlice): boolean {
  return (
    a.active === b.active &&
    a.enabled === b.enabled &&
    a.disabledReason === b.disabledReason &&
    a.hint === b.hint &&
    a.value === b.value
  );
}

/** The words of one toolbar slot. @internal */
export interface SlotWords {
  /** The accessible name. */
  readonly label: string;
  /** The disabled reason or the hint: the accessible description, or null. */
  readonly description: string | null;
  /**
   * The tooltip: the label, and the disabled reason after it when there is one; else the label
   * with the hint on a second line.
   */
  readonly title: string;
}

/** The words of a slot with the label key `labelKey` and the state `command`. @internal */
export function slotWords(
  labelKey: string,
  command: Pick<EditorCommandSlice, 'disabledReason' | 'hint'>,
  t: EditorTranslate
): SlotWords {
  const label = t(labelKey);
  return {
    label,
    description: command.disabledReason ?? command.hint,
    title: command.disabledReason
      ? t('toolbar.disabledTitle', { label, reason: command.disabledReason })
      : command.hint
        ? t('toolbar.hintTitle', { label, hint: command.hint })
        : label,
  };
}

/**
 * One notice of the status strip. While `on`, its live text is the full `text`; `short` shows
 * the brief text in its place, visually only. @internal
 */
export interface StatusNotice {
  readonly tone?: 'info' | 'success' | 'error';
  readonly id:
    | 'refused'
    | 'unknown'
    | 'connection'
    | 'pasteBelowTable'
    | 'formulaReplaced'
    | 'textEntry'
    | 'stale'
    | 'pivot'
    | 'filter'
    | 'protected'
    | 'conditionalHidden'
    | 'pastLimit'
    | 'viewWaits';
  readonly on: boolean;
  readonly short: boolean;
  /**
   * Whether the notice warns that a result can be wrong or that work can be lost. The strip
   * directly after the grid shows such a notice before every other notice, also beside a refusal.
   */
  readonly pinned?: boolean;
  readonly text: string;
  /**
   * The sentences of `text`, when a sentence can come or go while the notice stays on, else
   * undefined. The live node then announces only the sentence that comes.
   */
  readonly sentences?: readonly string[];
  readonly brief: string;
}

function noticeTone(key: NonNullable<EditorSnapshot['connectionNotice']>): StatusNotice['tone'] {
  switch (key) {
    case 'current':
      return 'success';
    case 'waiting':
    case 'calculating':
    case 'receiving':
    case 'visible':
      return 'info';
    case 'failed':
    case 'error':
    case 'unauthorized':
      return 'error';
    default:
      return undefined;
  }
}

/** Whether a connection notice is a warning or an error, not the progress of the session. */
const warns = (key: EditorSnapshot['connectionNotice']): boolean => {
  if (!key) return false;
  const tone = noticeTone(key);
  return tone !== 'info' && tone !== 'success';
};

/**
 * The connection notices that tell the user how to keep or recover their work. No other message
 * shortens them, because a failed session accepts no edit that can end that message. Only a strip
 * directly after the grid with no room for the full text shows the short one (`editor.css`).
 */
const RECOVERY_NOTICES: ReadonlySet<EditorSnapshot['connectionNotice']> = new Set([
  'failed',
  'offline',
  'retry',
  'unauthorized',
] as const);

/**
 * What `StatusMessage` shows: the strip of a ready workbook (a refusal on its own row, and the
 * notices), or the message of an editor with no grid (its text, and the refusals under it).
 * @internal
 */
export type StatusView =
  | {
      readonly kind: 'strip';
      readonly refusal: string | null;
      readonly notices: readonly StatusNotice[];
    }
  | {
      readonly kind: 'message';
      /** `alert` for a failed open, else `status`. */
      readonly role: 'alert' | 'status';
      readonly text: string;
      readonly refusals: readonly string[];
    };

/**
 * The full notice explains the corner marks. The short notice states the risk. An
 * editor with no connected session gives the next step: after an edit, the saved copy keeps
 * `x:calcPr/@fullCalcOnLoad`, so an application that calculates does so when it opens the copy
 * (`CT_CalcPr`, ECMA-376 Part 1, 18.2.2). A session has its own next step. While it withholds
 * the stored results, the grid shows no mark (`layoutWindow`).
 */
const staleText = (withheld: boolean | undefined) =>
  withheld
    ? { text: 'status.staleWithheld', brief: 'status.staleWithheld' }
    : {
        text: withheld === undefined ? 'status.stale' : 'status.staleStored',
        brief: 'status.staleShort',
      };

/**
 * The status strip of `snap` (`statusSlice`), with `modeWaits` when a change of the `mode` prop
 * to view mode waits for the open cell edit. While a workbook is ready, the strip shows every
 * notice, empty when it is off, so a screen reader announces each one when its text arrives.
 * When more than one message shows, a notice shows its short text, except a connection notice
 * that tells how to recover (`RECOVERY_NOTICES`). The edits without a confirmed value come first,
 * and their short text still names the cell. Without a grid, a refusal shows under the
 * message: a refused save, or an open edit that a load or `close()` dropped.
 * @internal
 */
export function statusView(
  snap: ReturnType<typeof statusSlice>,
  modeWaits: boolean,
  t: EditorTranslate
): StatusView {
  if (snap.status === 'ready') {
    const refusal = snap.refusal ? refusalText(snap.refusal, t, snap.numberLocale) : null;
    const pastLimit = snap.partsPastLimit.length > 0;
    const pivot = snap.pivotKind
      ? pivotNoticeText(
          {
            kind: snap.pivotKind,
            name: snap.pivotName,
            sheet: snap.pivotSheet,
            count: snap.pivotCount,
            reason: snap.pivotReason,
            otherStale: snap.pivotOtherStale,
          },
          t
        )
      : null;
    const pasted = snap.pasteBelowTable ? pasteBelowTableText(snap.pasteBelowTable, t) : null;
    const replaced =
      snap.replacedCount > 0
        ? formulaReplacementText(
            {
              count: snap.replacedCount,
              ref: snap.replacedRef,
              column: snap.replacedColumn,
              canUndo: snap.replacedCanUndo,
            },
            t
          )
        : null;
    const entry = snap.textEntry ? textEntryNoticeText(snap.textEntry, t, snap.numberLocale) : null;
    const filter =
      snap.filterTables > 0 ||
      snap.filterWorksheet ||
      snap.filterHiddenTables > 0 ||
      snap.filterHiddenWorksheet
        ? filterNoticeText(
            {
              table: snap.filterTable,
              tables: snap.filterTables,
              worksheet: snap.filterWorksheet,
              hiddenTable: snap.filterHiddenTable,
              hiddenTables: snap.filterHiddenTables,
              hiddenWorksheet: snap.filterHiddenWorksheet,
            },
            t
          )
        : null;
    const connection = snap.connectionNotice;
    const recovery = RECOVERY_NOTICES.has(connection);
    // A session that must reconnect, or lost access, takes no edit: its notice says what to do.
    const next = connection !== 'retry' && connection !== 'unauthorized';
    const refused = snap.refusedEdits && outcomeText('refused', snap.refusedEdits, next, t);
    const unknown = snap.unknownEdits && outcomeText('unknown', snap.unknownEdits, next, t);
    // A connection warning cannot replace a warning about stored values still on screen.
    const stale = snap.stale && (!connection || !snap.resultsWithheld);
    const staleNotice = staleText(snap.resultsWithheld);
    const shown = [
      // The input of an edit without a confirmed value is in no cell, so it comes first.
      refusal !== null || !!refused || !!unknown,
      // The results of the last command come before the states of the sheet. The paste and the
      // replaced formula are first: their notices end at the next change, and the notice of the
      // text then shows in full.
      pasted !== null,
      replaced !== null,
      entry !== null,
      stale || !!connection,
      pivot !== null,
      filter !== null,
      snap.protected,
      snap.conditionalHidden,
      pastLimit,
      modeWaits,
    ];
    // A notice is short when any message before it shows.
    const before = (at: number) => shown.slice(0, at).some(Boolean);
    const notices: StatusNotice[] = [
      {
        id: 'pasteBelowTable',
        on: pasted !== null,
        short: before(1) || recovery,
        text: pasted?.text ?? '',
        brief: pasted?.brief ?? '',
      },
      {
        id: 'formulaReplaced',
        tone: 'info',
        on: replaced !== null,
        short: before(2) || recovery,
        text: replaced?.sentences.join(' ') ?? '',
        sentences: replaced?.sentences ?? [],
        brief: replaced?.brief ?? '',
      },
      {
        id: 'textEntry',
        on: entry !== null,
        short: before(3) || recovery,
        text: entry?.text ?? '',
        brief: entry?.brief ?? '',
      },
      {
        id: 'stale',
        on: stale,
        short: before(4) || !!connection,
        pinned: stale,
        text: t(staleNotice.text),
        brief: t(staleNotice.brief),
      },
      {
        id: 'pivot',
        on: pivot !== null,
        short: before(5),
        text: pivot?.text ?? '',
        brief: pivot?.brief ?? '',
      },
      {
        id: 'filter',
        on: filter !== null,
        short: before(6),
        text: filter?.text ?? '',
        brief: filter?.brief ?? '',
      },
      {
        id: 'protected',
        on: snap.protected,
        short: before(7),
        text: t('status.protected'),
        brief: t('status.protectedShort'),
      },
      {
        id: 'conditionalHidden',
        on: snap.conditionalHidden,
        short: before(8),
        text: t('status.conditionalHidden'),
        brief: t('status.conditionalHiddenShort'),
      },
      {
        id: 'pastLimit',
        on: pastLimit,
        short: before(9),
        text: pastLimitText(snap.partsPastLimit, t),
        brief: t('status.pastLimit.short'),
      },
      {
        id: 'viewWaits',
        on: modeWaits,
        short: before(10),
        text: t('status.viewWaits'),
        brief: t('status.viewWaitsShort'),
      },
    ];
    if (snap.resultsWithheld !== undefined) {
      // Keep the live region mounted between messages in a connected editor.
      notices.unshift(
        {
          id: 'refused',
          on: !!refused,
          short: refusal !== null || recovery,
          text: refused?.text ?? '',
          brief: refused?.brief ?? '',
          tone: 'error',
        },
        {
          id: 'unknown',
          on: !!unknown,
          short: refusal !== null || !!refused || recovery,
          text: unknown?.text ?? '',
          brief: unknown?.brief ?? '',
        },
        {
          id: 'connection',
          on: !!connection,
          short: before(4) && !recovery,
          pinned: warns(connection),
          text: connection ? t(`status.connection.${connection}.text`) : '',
          brief: connection ? t(`status.connection.${connection}.short`) : '',
          tone: connection && noticeTone(connection),
        }
      );
    }
    return { kind: 'strip', refusal, notices };
  }
  // The drop of typed text stays shown when a later command is refused with `loading`.
  const refusals = [
    ...(snap.editDropped && snap.refusal?.code !== 'edit-dropped'
      ? [refusalText({ code: 'edit-dropped' }, t, snap.numberLocale)]
      : []),
    ...(snap.refusal ? [refusalText(snap.refusal, t, snap.numberLocale)] : []),
  ];
  if (snap.status === 'failed') {
    const code = snap.failure;
    const text =
      code === 'fonts'
        ? t('status.failed.fonts')
        : code === 'no-worksheet'
          ? t('status.failed.noWorksheet')
          : code === 'read'
            ? t('status.failed.read')
            : packageFailureText({ limit: snap.failureLimit, part: snap.failurePart }, t);
    return { kind: 'message', role: 'alert', text, refusals };
  }
  return {
    kind: 'message',
    role: 'status',
    text: snap.status === 'loading' ? t('status.loading') : t('status.empty'),
    refusals,
  };
}
