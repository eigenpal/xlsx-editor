/** @jsxImportSource react */
// The table dialog of the `table.filter` slot: sort the records of the active table, or of the
// active worksheet filter, by a column, and show the records that hold the checked values. The model and every word come from core
// (`table-dialog.ts`), so this file renders one view and sends each press to the model. Column
// names and values are file text: they render as text only.
//
// The buttons that can turn off while they have the focus (sort, the pages) stay focusable with
// `aria-disabled`, as the toolbar controls do, so the focus never drops to the page. So does a
// value that can show no record. The question about hidden records takes the place of the sort and
// the filter, so no other action can run while it is open.

import { useEffect, useId, useLayoutEffect, useRef, useSyncExternalStore } from 'react';
import {
  scrollIntoNearestScroller,
  type TableDialog as TableDialogModel,
} from '@xlsx-editor.dev/core/editor';
import { DialogFrame } from '../dialog-frame.tsx';
import { useEditorSnapshot, useTranslation, useXlsxEditor } from '../context.ts';

/** A button that keeps the focus while it is off. */
function ActionButton({
  label,
  enabled = true,
  describedBy,
  onPress,
}: {
  readonly label: string;
  readonly enabled?: boolean;
  readonly describedBy?: string | undefined;
  readonly onPress: () => void;
}) {
  return (
    <button
      type="button"
      className="xlsx-dialog__button"
      aria-disabled={enabled ? undefined : true}
      aria-describedby={describedBy}
      onClick={() => {
        if (enabled) onPress();
      }}
    >
      {label}
    </button>
  );
}

export function TableDialog({
  model,
  returnTo,
  onGridFocus,
  onClose,
}: {
  readonly model: TableDialogModel;
  readonly returnTo: HTMLElement | null;
  readonly onGridFocus: (() => void) | undefined;
  readonly onClose: () => void;
}) {
  const editor = useXlsxEditor();
  const { t } = useTranslation();
  const { numberLocale } = useEditorSnapshot();
  const state = useSyncExternalStore(model.subscribe, model.state, model.state);
  const view = model.view(t, numberLocale);
  const sortText = view.sortReason ?? view.sortNote;
  const all = useRef<HTMLInputElement>(null);
  const column = useRef<HTMLSelectElement>(null);
  const question = useRef<HTMLDivElement>(null);
  const error = useRef<HTMLParagraphElement>(null);
  const id = useId();
  const ids = {
    column: `${id}-column`,
    range: `${id}-range`,
    note: `${id}-note`,
    sort: `${id}-sort`,
    filter: `${id}-filter`,
    confirm: `${id}-confirm`,
  };
  const { closed, focus, focusCount, errorCount } = state;
  // In the layout effect: the grid then takes the focus in the task of the press, so the live
  // region keeps what the action said (`LiveAnnouncer.entered` in core). A passive effect can run
  // in a later task, and the words of the active cell then replace the result.
  useLayoutEffect(() => {
    if (closed) onClose();
  }, [closed, onClose]);
  // A question takes the focus. After an action that removed its own control, the column list does.
  useEffect(() => {
    if (focus === 'confirm') return question.current?.focus();
    const list = column.current;
    const dialog = list?.closest('[role="dialog"]');
    if (focus === 'column' && !dialog?.contains(dialog.ownerDocument.activeElement)) list?.focus();
  }, [focus, focusCount]);
  // In a low window the dialog scrolls, and Apply stays at its foot: a reason above it must show.
  useEffect(() => {
    const at = error.current;
    if (errorCount > 0 && at) scrollIntoNearestScroller(at, at.closest('[role="dialog"]'));
  }, [errorCount]);
  // The browser clears `indeterminate` on each press, also when the state stays partly checked.
  useEffect(() => {
    if (all.current) all.current.indeterminate = view.all === 'mixed';
  });
  return (
    <DialogFrame
      kind="table"
      label={view.title}
      onClose={onClose}
      onRestoreFocus={(opener) => {
        const back = model.state().closed ? null : (returnTo ?? opener);
        if (back?.isConnected) back.focus({ preventScroll: true });
        else {
          onGridFocus?.();
          editor?.focus();
        }
      }}
      onKeyDown={(event) => {
        // Enter applies from the column list and from a check box; a button keeps its own Enter.
        const tag = (event.target as Element).tagName;
        if (event.key !== 'Enter' || (tag !== 'INPUT' && tag !== 'SELECT')) return;
        event.preventDefault();
        if (view.canApply) model.apply();
      }}
    >
      <div className="xlsx-dialog__header">
        <h2 className="xlsx-dialog__title">{view.title}</h2>
      </div>
      <div className="xlsx-dialog__body">
        <label className="xlsx-dialog__label" htmlFor={ids.column}>
          {t('dialogs.table.column')}
        </label>
        <select
          ref={column}
          id={ids.column}
          name="xlsx-table-column"
          className="xlsx-dialog__select"
          aria-describedby={
            [view.rangeNote && ids.range, view.hiddenNote && ids.note].filter(Boolean).join(' ') ||
            undefined
          }
          value={view.column}
          onChange={(e) => model.setColumn(Number(e.currentTarget.value))}
        >
          {view.columns.map((c) => (
            <option key={c.id} value={c.id}>
              {c.label}
            </option>
          ))}
        </select>
        {view.rangeNote ? (
          <p id={ids.range} className="xlsx-dialog__hint">
            {view.rangeNote}
          </p>
        ) : null}
        {view.hiddenNote ? (
          <p id={ids.note} className="xlsx-dialog__hint">
            {view.hiddenNote}
          </p>
        ) : null}
        {view.showHidden && !view.confirm ? (
          <div className="xlsx-dialog__actions">
            <ActionButton
              label={view.showHidden}
              describedBy={ids.note}
              onPress={() => model.askToShow()}
            />
          </div>
        ) : null}
        <div role="status" className="xlsx-dialog__status">
          {/* A new key says an equal notice again. */}
          <span key={state.noticeCount}>{view.status}</span>
        </div>
        {/* A new key on each refused action mounts the alert again, so it is announced again. */}
        <p key={errorCount} ref={error} role="alert" className="xlsx-dialog__error">
          {view.error}
        </p>
        {view.confirm ? (
          <div
            ref={question}
            role="group"
            tabIndex={-1}
            className="xlsx-dialog__group xlsx-dialog__question"
            aria-labelledby={ids.confirm}
            aria-describedby={`${ids.confirm}-text`}
          >
            <h3 id={ids.confirm} className="xlsx-dialog__label">
              {view.confirm.title}
            </h3>
            <div id={`${ids.confirm}-text`}>
              {view.confirm.lines.map((line) => (
                <p key={line} className="xlsx-dialog__hint">
                  {line}
                </p>
              ))}
            </div>
            <div className="xlsx-dialog__actions">
              <ActionButton label={view.confirm.back} onPress={() => model.answer('back')} />
              {view.confirm.clear ? (
                <ActionButton label={view.confirm.clear} onPress={() => model.answer('clear')} />
              ) : null}
              {view.confirm.show ? (
                <ActionButton label={view.confirm.show} onPress={() => model.answer('show')} />
              ) : null}
              {view.confirm.sort ? (
                <ActionButton label={view.confirm.sort} onPress={() => model.answer('sort')} />
              ) : null}
            </div>
          </div>
        ) : (
          <>
            <fieldset className="xlsx-dialog__group">
              <legend className="xlsx-dialog__label">{t('dialogs.table.sort')}</legend>
              <div className="xlsx-dialog__actions">
                <ActionButton
                  label={t('dialogs.table.ascending')}
                  enabled={!view.sortReason}
                  describedBy={sortText ? ids.sort : undefined}
                  onPress={() => model.sort(false)}
                />
                <ActionButton
                  label={t('dialogs.table.descending')}
                  enabled={!view.sortReason}
                  describedBy={sortText ? ids.sort : undefined}
                  onPress={() => model.sort(true)}
                />
              </div>
              {sortText ? (
                <p id={ids.sort} className="xlsx-dialog__hint">
                  {sortText}
                </p>
              ) : null}
            </fieldset>
            <fieldset
              className="xlsx-dialog__group"
              aria-describedby={view.filterReason || view.filterNote ? ids.filter : undefined}
            >
              <legend className="xlsx-dialog__label">{t('dialogs.table.filter')}</legend>
              {view.filterReason || view.filterNote ? (
                <p id={ids.filter} className="xlsx-dialog__hint">
                  {view.filterReason ?? view.filterNote}
                </p>
              ) : null}
              {view.filterReason ? null : (
                <>
                  <label className="xlsx-dialog__choice">
                    <input
                      ref={all}
                      type="checkbox"
                      checked={view.all === 'checked'}
                      aria-disabled={view.allLocked || undefined}
                      onClick={(e) => {
                        if (view.allLocked) e.preventDefault();
                      }}
                      onChange={() => {
                        if (!view.allLocked) model.checkAll(view.allNext);
                      }}
                    />
                    <span className="xlsx-dialog__choice-text">{t('dialogs.table.all')}</span>
                  </label>
                  {/* A new column or page mounts a new list, so it starts at its top. */}
                  <div key={view.listKey} className="xlsx-dialog__choices">
                    {view.choices.map((c) => (
                      <label
                        key={c.text ?? ''}
                        className={
                          c.locked
                            ? 'xlsx-dialog__choice xlsx-dialog__choice--locked'
                            : 'xlsx-dialog__choice'
                        }
                        title={c.label}
                      >
                        <input
                          type="checkbox"
                          checked={c.checked}
                          aria-disabled={c.locked || undefined}
                          onClick={(e) => {
                            if (c.locked) e.preventDefault();
                          }}
                          onChange={(e) => model.check(c.text, e.currentTarget.checked)}
                        />
                        <span className="xlsx-dialog__choice-text" dir="auto">
                          {c.label}
                        </span>
                        <span className="xlsx-dialog__choice-count">{c.count}</span>
                      </label>
                    ))}
                  </div>
                  {view.paging ? (
                    <div className="xlsx-dialog__actions">
                      <ActionButton
                        label={t('dialogs.table.previous')}
                        enabled={view.paging.previous}
                        onPress={() => model.movePage(-1)}
                      />
                      <span role="status" className="xlsx-dialog__hint">
                        {view.paging.text}
                      </span>
                      <ActionButton
                        label={t('dialogs.table.next')}
                        enabled={view.paging.next}
                        onPress={() => model.movePage(1)}
                      />
                    </div>
                  ) : null}
                </>
              )}
              {view.canClearAll ? (
                <div className="xlsx-dialog__actions">
                  <ActionButton
                    label={t('dialogs.table.clearColumn')}
                    enabled={view.canClearColumn}
                    onPress={() => model.clear(false)}
                  />
                  <ActionButton
                    label={t('dialogs.table.clearAll')}
                    onPress={() => model.clear(true)}
                  />
                  <ActionButton
                    label={t('dialogs.table.reapply')}
                    enabled={view.canReapply}
                    onPress={() => model.reapply()}
                  />
                </div>
              ) : null}
            </fieldset>
          </>
        )}
      </div>
      <div className="xlsx-dialog__footer">
        <button type="button" className="xlsx-dialog__button" onClick={onClose}>
          {t(view.canApply ? 'common.cancel' : 'dialogs.table.close')}
        </button>
        {view.canApply ? (
          <button
            type="button"
            className="xlsx-dialog__button xlsx-dialog__button--primary"
            data-slot="table.filter"
            onClick={() => model.apply()}
          >
            {t('common.apply')}
          </button>
        ) : null}
      </div>
    </DialogFrame>
  );
}
