/** @jsxImportSource vue */
// The table dialog of the `table.filter` slot: the Vue twin of the React adapter's
// `toolbar/TableDialog.tsx`. The model and every word come from core (`table-dialog.ts`), so this
// file renders one view and sends each press to the model. Column names and values are file text:
// they render as text only. A button that turns off keeps the focus, with `aria-disabled`, and so
// does a value that can show no record. The question about hidden records takes the place of the
// sort and the filter.

import {
  computed,
  defineComponent,
  onBeforeUnmount,
  onMounted,
  onUpdated,
  shallowRef,
  useId,
  watch,
  type PropType,
} from 'vue';
import {
  scrollIntoNearestScroller,
  type TableDialog as TableDialogModel,
} from '@xlsx-editor.dev/core/editor';
import { DialogFrame } from '../dialog-frame.tsx';
import { useEditorSnapshot, useTranslation, useXlsxEditor } from '../context.ts';

/** A button that keeps the focus while it is off. */
function actionButton(
  label: string,
  onPress: () => void,
  { enabled = true, describedBy }: { enabled?: boolean; describedBy?: string | undefined } = {}
) {
  return (
    <button
      type="button"
      class="xlsx-dialog__button"
      aria-disabled={enabled ? undefined : 'true'}
      aria-describedby={describedBy}
      onClick={() => {
        if (enabled) onPress();
      }}
    >
      {label}
    </button>
  );
}

export const TableDialog = defineComponent({
  name: 'XlsxTableDialog',
  props: {
    model: { type: Object as PropType<TableDialogModel>, required: true },
    returnTo: { type: Object as PropType<HTMLElement | null>, default: null },
    onGridFocus: { type: Function as PropType<() => void>, default: undefined },
    onClose: { type: Function as PropType<() => void>, required: true },
  },
  setup(props) {
    const editor = useXlsxEditor();
    const { t } = useTranslation();
    const snapshot = useEditorSnapshot();
    const { model } = props;
    const state = shallowRef(model.state());
    let off: (() => void) | null = null;
    onMounted(() => {
      off = model.subscribe(() => {
        state.value = model.state();
      });
      state.value = model.state();
    });
    onBeforeUnmount(() => off?.());
    watch(
      () => state.value.closed,
      (closed) => {
        if (closed) props.onClose();
      },
      { flush: 'post' }
    );
    const view = computed(() => {
      void state.value;
      return model.view(t, snapshot.value.numberLocale);
    });
    const id = useId();
    const ids = {
      column: `${id}-column`,
      range: `${id}-range`,
      note: `${id}-note`,
      sort: `${id}-sort`,
      filter: `${id}-filter`,
      confirm: `${id}-confirm`,
    };
    // A question takes the focus. After an action that removed its own control, the column list
    // does.
    const column = shallowRef<HTMLSelectElement | null>(null);
    const question = shallowRef<HTMLDivElement | null>(null);
    const error = shallowRef<HTMLParagraphElement | null>(null);
    // The browser changes both properties on a press. Vue writes a property only when its value
    // differs from the render before, so a state that stays partly checked needs this write.
    const all = shallowRef<HTMLInputElement | null>(null);
    onUpdated(() => {
      if (!all.value) return;
      all.value.checked = view.value.all === 'checked';
      all.value.indeterminate = view.value.all === 'mixed';
    });
    watch(
      () => state.value.focusCount,
      () => {
        const { focus } = state.value;
        if (focus === 'confirm') return question.value?.focus();
        const list = column.value;
        const dialog = list?.closest('[role="dialog"]');
        if (focus === 'column' && !dialog?.contains(dialog.ownerDocument.activeElement))
          list?.focus();
      },
      { flush: 'post' }
    );
    // In a low window the dialog scrolls, and Apply stays at its foot: a reason above it must show.
    watch(
      () => state.value.errorCount,
      () => {
        const at = error.value;
        if (at) scrollIntoNearestScroller(at, at.closest('[role="dialog"]'));
      },
      { flush: 'post' }
    );
    return () => {
      const v = view.value;
      const sortText = v.sortReason ?? v.sortNote;
      const sorts = {
        enabled: !v.sortReason,
        describedBy: sortText ? ids.sort : undefined,
      };
      const filterText = v.filterReason ?? v.filterNote;
      return (
        <DialogFrame
          kind="table"
          label={v.title}
          onClose={props.onClose}
          onRestoreFocus={(opener: HTMLElement | null) => {
            const back = model.state().closed ? null : (props.returnTo ?? opener);
            if (back?.isConnected) back.focus({ preventScroll: true });
            else {
              props.onGridFocus?.();
              editor.value?.focus();
            }
          }}
          onKeyDown={(event: KeyboardEvent) => {
            // Enter applies from the column list and from a check box; a button keeps its own
            // Enter.
            const tag = (event.target as Element).tagName;
            if (event.key !== 'Enter' || (tag !== 'INPUT' && tag !== 'SELECT')) return;
            event.preventDefault();
            if (view.value.canApply) model.apply();
          }}
        >
          {{
            default: () => (
              <>
                <div class="xlsx-dialog__header">
                  <h2 class="xlsx-dialog__title">{v.title}</h2>
                </div>
                <div class="xlsx-dialog__body">
                  <label class="xlsx-dialog__label" for={ids.column}>
                    {t('dialogs.table.column')}
                  </label>
                  <select
                    ref={column}
                    id={ids.column}
                    name="xlsx-table-column"
                    class="xlsx-dialog__select"
                    aria-describedby={
                      [v.rangeNote && ids.range, v.hiddenNote && ids.note]
                        .filter(Boolean)
                        .join(' ') || undefined
                    }
                    value={v.column}
                    onChange={(e: Event) =>
                      model.setColumn(Number((e.currentTarget as HTMLSelectElement).value))
                    }
                  >
                    {v.columns.map((c) => (
                      <option key={c.id} value={c.id}>
                        {c.label}
                      </option>
                    ))}
                  </select>
                  {v.rangeNote ? (
                    <p id={ids.range} class="xlsx-dialog__hint">
                      {v.rangeNote}
                    </p>
                  ) : null}
                  {v.hiddenNote ? (
                    <p id={ids.note} class="xlsx-dialog__hint">
                      {v.hiddenNote}
                    </p>
                  ) : null}
                  {v.showHidden && !v.confirm ? (
                    <div class="xlsx-dialog__actions">
                      {actionButton(v.showHidden, () => model.askToShow(), {
                        describedBy: ids.note,
                      })}
                    </div>
                  ) : null}
                  <div role="status" class="xlsx-dialog__status">
                    {/* A new key says an equal notice again. */}
                    <span key={state.value.noticeCount}>{v.status}</span>
                  </div>
                  {/* A new key on each refused action mounts the alert again, so it is announced again. */}
                  <p
                    key={state.value.errorCount}
                    ref={error}
                    role="alert"
                    class="xlsx-dialog__error"
                  >
                    {v.error}
                  </p>
                  {v.confirm ? (
                    <div
                      ref={question}
                      role="group"
                      tabindex={-1}
                      class="xlsx-dialog__group xlsx-dialog__question"
                      aria-labelledby={ids.confirm}
                      aria-describedby={`${ids.confirm}-text`}
                    >
                      <h3 id={ids.confirm} class="xlsx-dialog__label">
                        {v.confirm.title}
                      </h3>
                      <div id={`${ids.confirm}-text`}>
                        {v.confirm.lines.map((line) => (
                          <p key={line} class="xlsx-dialog__hint">
                            {line}
                          </p>
                        ))}
                      </div>
                      <div class="xlsx-dialog__actions">
                        {actionButton(v.confirm.back, () => model.answer('back'))}
                        {v.confirm.clear
                          ? actionButton(v.confirm.clear, () => model.answer('clear'))
                          : null}
                        {v.confirm.show
                          ? actionButton(v.confirm.show, () => model.answer('show'))
                          : null}
                        {v.confirm.sort
                          ? actionButton(v.confirm.sort, () => model.answer('sort'))
                          : null}
                      </div>
                    </div>
                  ) : (
                    <>
                      <fieldset class="xlsx-dialog__group">
                        <legend class="xlsx-dialog__label">{t('dialogs.table.sort')}</legend>
                        <div class="xlsx-dialog__actions">
                          {actionButton(
                            t('dialogs.table.ascending'),
                            () => model.sort(false),
                            sorts
                          )}
                          {actionButton(
                            t('dialogs.table.descending'),
                            () => model.sort(true),
                            sorts
                          )}
                        </div>
                        {sortText ? (
                          <p id={ids.sort} class="xlsx-dialog__hint">
                            {sortText}
                          </p>
                        ) : null}
                      </fieldset>
                      <fieldset
                        class="xlsx-dialog__group"
                        aria-describedby={filterText ? ids.filter : undefined}
                      >
                        <legend class="xlsx-dialog__label">{t('dialogs.table.filter')}</legend>
                        {filterText ? (
                          <p id={ids.filter} class="xlsx-dialog__hint">
                            {filterText}
                          </p>
                        ) : null}
                        {v.filterReason ? null : (
                          <>
                            <label class="xlsx-dialog__choice">
                              <input
                                ref={all}
                                type="checkbox"
                                checked={v.all === 'checked'}
                                indeterminate={v.all === 'mixed'}
                                aria-disabled={v.allLocked ? 'true' : undefined}
                                onClick={(e: Event) => {
                                  if (v.allLocked) e.preventDefault();
                                }}
                                onChange={() => {
                                  if (!v.allLocked) model.checkAll(v.allNext);
                                }}
                              />
                              <span class="xlsx-dialog__choice-text">{t('dialogs.table.all')}</span>
                            </label>
                            {/* A new column or page mounts a new list, so it starts at its top. */}
                            <div key={v.listKey} class="xlsx-dialog__choices">
                              {v.choices.map((c) => (
                                <label
                                  key={c.text ?? ''}
                                  class={[
                                    'xlsx-dialog__choice',
                                    { 'xlsx-dialog__choice--locked': c.locked },
                                  ]}
                                  title={c.label}
                                >
                                  <input
                                    type="checkbox"
                                    checked={c.checked}
                                    aria-disabled={c.locked ? 'true' : undefined}
                                    onClick={(e: Event) => {
                                      if (c.locked) e.preventDefault();
                                    }}
                                    onChange={(e: Event) =>
                                      model.check(
                                        c.text,
                                        (e.currentTarget as HTMLInputElement).checked
                                      )
                                    }
                                  />
                                  <span class="xlsx-dialog__choice-text" dir="auto">
                                    {c.label}
                                  </span>
                                  <span class="xlsx-dialog__choice-count">{c.count}</span>
                                </label>
                              ))}
                            </div>
                            {v.paging ? (
                              <div class="xlsx-dialog__actions">
                                {actionButton(
                                  t('dialogs.table.previous'),
                                  () => model.movePage(-1),
                                  {
                                    enabled: v.paging.previous,
                                  }
                                )}
                                <span role="status" class="xlsx-dialog__hint">
                                  {v.paging.text}
                                </span>
                                {actionButton(t('dialogs.table.next'), () => model.movePage(1), {
                                  enabled: v.paging.next,
                                })}
                              </div>
                            ) : null}
                          </>
                        )}
                        {v.canClearAll ? (
                          <div class="xlsx-dialog__actions">
                            {actionButton(
                              t('dialogs.table.clearColumn'),
                              () => model.clear(false),
                              {
                                enabled: v.canClearColumn,
                              }
                            )}
                            {actionButton(t('dialogs.table.clearAll'), () => model.clear(true))}
                            {actionButton(t('dialogs.table.reapply'), () => model.reapply(), {
                              enabled: v.canReapply,
                            })}
                          </div>
                        ) : null}
                      </fieldset>
                    </>
                  )}
                </div>
                <div class="xlsx-dialog__footer">
                  <button type="button" class="xlsx-dialog__button" onClick={props.onClose}>
                    {t(v.canApply ? 'common.cancel' : 'dialogs.table.close')}
                  </button>
                  {v.canApply ? (
                    <button
                      type="button"
                      class="xlsx-dialog__button xlsx-dialog__button--primary"
                      data-slot="table.filter"
                      onClick={() => model.apply()}
                    >
                      {t('common.apply')}
                    </button>
                  ) : null}
                </div>
              </>
            ),
          }}
        </DialogFrame>
      );
    };
  },
});
