/** @jsxImportSource vue */
// The editor chrome: the zoom control, the selection totals, and the status messages (the formula
// bar is in `FormulaBar.tsx`). The Vue twin of the React adapter's `chrome.tsx`. Each part reads its
// slice of the editor snapshot (`useEditorState`), so it renders only when that slice changes,
// and calls the editor; none holds state of its own. Chrome `mousedown` keeps the keyboard on
// the grid (AGENTS.md "Conventions", focus stealing). Each part takes DOCX Editor's `t` prop and
// sets the chrome direction on its element (`usePartTranslation` in `locale.ts`).

import {
  defineComponent,
  shallowRef,
  watch,
  type ExtractPublicPropTypes,
  type PropType,
} from 'vue';
import {
  MAX_ZOOM,
  MIN_ZOOM,
  keepGridFocus,
  keepRefusalInView,
  sameSlice,
  selectionTotalsSlice,
  selectionTotalsView,
  statusSlice,
  statusView,
  zoomSlice,
  type ChromePartTranslate,
} from '@xlsx-editor.dev/core/editor';
import { useEditorState, useLayoutPart, useViewModeWaits, useXlsxEditor } from './context.ts';
import { CloseIcon, ExpandIcon, ZoomInIcon, ZoomOutIcon } from './icons.tsx';
import { usePartTranslation } from './locale.ts';

const zoomControlProps = {
  /**
   * The label resolver of the control: a key and the values of its placeholders, as DOCX Editor's
   * `t` prop. A key that it leaves unresolved reads the root's `locale`. Keep it stable, for
   * example from `useChromeTranslate(overrides)`.
   */
  t: { type: Function as PropType<ChromePartTranslate>, default: undefined },
} as const;

/** Props for `ZoomControl`, the twin of React's `ZoomControlProps`. @public */
export type ZoomControlProps = ExtractPublicPropTypes<typeof zoomControlProps>;

const selectionTotalsProps = {
  t: { type: Function as PropType<ChromePartTranslate>, default: undefined },
} as const;

/** Props for `SelectionTotals`, the twin of React's `SelectionTotalsProps`. @public */
export interface SelectionTotalsProps {
  /**
   * The label resolver of the totals: a key and the values of its placeholders, as DOCX Editor's
   * `t` prop. A key that it leaves unresolved reads the root's `locale`. Keep it stable, for
   * example from `useChromeTranslate(overrides)`.
   */
  readonly t?: ChromePartTranslate;
}

const statusMessageProps = {
  /**
   * The label resolver of the messages: a key and the values of its placeholders, as DOCX Editor's
   * `t` prop. A key that it leaves unresolved reads the root's `locale`. Keep it stable, for
   * example from `useChromeTranslate(overrides)`.
   */
  t: { type: Function as PropType<ChromePartTranslate>, default: undefined },
} as const;

/** Props for `StatusMessage`, the twin of React's `StatusMessageProps`. @public */
export type StatusMessageProps = ExtractPublicPropTypes<typeof statusMessageProps>;

/** Zoom out, the zoom level (press to reset to 100%), and zoom in. @public */
export const ZoomControl = defineComponent({
  name: 'ZoomControl',
  props: zoomControlProps,
  setup(props) {
    const { t, dir } = usePartTranslation('ZoomControl', () => props.t);
    const editor = useXlsxEditor();
    const snap = useEditorState(zoomSlice, sameSlice);
    return () => {
      const { status, zoom } = snap.value;
      if (status !== 'ready') return null;
      const level = `${Math.round(zoom * 100)}%`;
      // At a limit the button stays focusable with `aria-disabled` and its press does nothing,
      // as the toolbar's controls do: a `disabled` button would drop the focus to the page.
      const atMin = zoom <= MIN_ZOOM;
      const atMax = zoom >= MAX_ZOOM;
      return (
        <div
          class="xlsx-zoom"
          dir={dir.value}
          role="group"
          aria-label={t('zoom.zoomLevel')}
          onMousedown={keepGridFocus}
        >
          <button
            type="button"
            aria-label={t('zoom.zoomOut')}
            title={t('zoom.zoomOut')}
            aria-disabled={atMin}
            onClick={() => {
              if (!atMin) editor.value?.zoomStep(-1);
            }}
          >
            <ZoomOutIcon />
          </button>
          <button
            type="button"
            class="xlsx-zoom-level"
            aria-label={t('zoom.resetAt', { level })}
            title={t('zoom.reset')}
            onClick={() => editor.value?.setZoom(1)}
          >
            {level}
          </button>
          <button
            type="button"
            aria-label={t('zoom.zoomIn')}
            title={t('zoom.zoomIn')}
            aria-disabled={atMax}
            onClick={() => {
              if (!atMax) editor.value?.zoomStep(1);
            }}
          >
            <ZoomInIcon />
          </button>
        </div>
      );
    };
  },
});

/**
 * The sum, the average, and the count of the visible numbers in a selection of more than one cell.
 * When a selected formula result can be out of date or a selected cell shows an error, it gives
 * that reason in place of the totals. It shows nothing for one cell or a selection with no number.
 * Place it in the footer. @public
 */
export const SelectionTotals = defineComponent({
  name: 'SelectionTotals',
  props: selectionTotalsProps,
  setup(props) {
    const { t, dir } = usePartTranslation('SelectionTotals', () => props.t);
    const slice = useEditorState(selectionTotalsSlice, sameSlice);
    // The status node stays mounted while it is empty, so a screen reader announces the totals
    // after the selection that they belong to. It takes no focus: a press on it keeps the grid's.
    return () => {
      if (!slice.value.ready) return null;
      const view = selectionTotalsView(slice.value, t);
      return (
        <div
          class="xlsx-selection-totals"
          dir={dir.value}
          role="status"
          aria-label={t('selectionTotals.label')}
          {...(view.hint ? { title: view.hint } : {})}
          onMousedown={keepGridFocus}
        >
          {view.items.map((item) => (
            <span key={item.id} class="xlsx-selection-total">
              {item.label} <bdi dir="ltr">{item.value}</bdi>
            </span>
          ))}
          {view.note && <span class="xlsx-selection-totals-note">{view.note}</span>}
          {view.message}
        </div>
      );
    };
  },
});

/**
 * One notice of the status strip: a live status node whose text is the full text while `on`.
 * `short` shows the brief text in its place, visually only: the full text stays in the node,
 * hidden from view, and the brief text is hidden from assistive technology. `pinned` names
 * a warning that keeps its place in the strip directly after the grid (its CSS in core). With `sentences`,
 * each sentence is a node of its own and the live node is not atomic, so a screen reader announces
 * only a sentence that comes, and nothing when one goes.
 */
function Notice(props: {
  on: boolean;
  short: boolean;
  pinned?: string;
  text: string;
  sentences?: readonly string[];
  brief: string;
  tone?: string;
  /** The label and the action of the close button, for a notice that the user can close. */
  close?: string;
  onClose?: () => void;
}) {
  const { on, short, text, sentences, brief } = props;
  return (
    <div
      class="xlsx-notice"
      data-tone={on ? props.tone : undefined}
      role="status"
      aria-atomic={sentences ? 'false' : undefined}
      {...(on ? { title: text } : {})}
      {...(on && short ? { 'data-short': '' } : {})}
      data-pinned={on ? props.pinned : undefined}
    >
      {on
        ? [
            <span class="xlsx-notice-full">
              {sentences?.map((s, i) => <span key={i}>{i > 0 ? ` ${s}` : s}</span>) ?? text}
            </span>,
            <span class="xlsx-notice-brief" aria-hidden="true">
              {brief}
            </span>,
            props.close === undefined ? null : (
              <button
                type="button"
                class="xlsx-notice-close"
                aria-label={props.close}
                title={props.close}
                onMousedown={keepGridFocus}
                onClick={props.onClose}
              >
                <CloseIcon />
              </button>
            ),
          ]
        : null}
    </div>
  );
}

/** The refusal of the status strip. While it shows, it stays in the part of the window that shows. */
const Refusal = defineComponent({
  name: 'XlsxEditorRefusal',
  props: { text: { type: String, required: true } },
  setup(props) {
    const element = shallowRef<HTMLElement | null>(null);
    watch(
      element,
      (el, _old, onCleanup) => {
        if (el) onCleanup(keepRefusalInView(el));
      },
      { flush: 'post' }
    );
    return () => (
      <div ref={element} class="xlsx-refusal">
        {props.text}
      </div>
    );
  },
});

/**
 * The state of the editor when it shows no grid, the reason the last edit was refused, the
 * stale-results notice, and the notice for conditional formatting that the grid can leave out
 * (`conditionalHidden`). The engine's live region announces the refusal, so the refusal here
 * has no live role: it is shown, not announced twice.
 *
 * Place it directly after `XlsxEditorContent`, in the same parent element. There, it keeps its room also
 * while it is empty, so no message moves or scrolls the cells. A message that does not fit has a
 * button that shows its full text. @public
 */
export const StatusMessage = defineComponent({
  name: 'StatusMessage',
  props: statusMessageProps,
  setup(props) {
    const { t, dir } = usePartTranslation('StatusMessage', () => props.t);
    const editor = useXlsxEditor();
    const snap = useEditorState(statusSlice, sameSlice);
    const modeWaits = useViewModeWaits();
    useLayoutPart('statusMessages');
    // The status strip is present while a workbook is ready, and the notices stay mounted as live
    // nodes. Directly below the grid it keeps one height, also with no message (its CSS in core), so
    // a message never changes the grid. A text that does not fit has the button at the end of the
    // strip. Core shows that button and opens the full texts (`strip-details.ts` there), so `hidden`
    // and `aria-expanded` never change here. A refusal also shows when an on-screen keyboard hides
    // the strip (`Refusal`). When more than one message shows, a notice shows its short text and
    // keeps its full text in `title`. The short text is visual only
    // (`Notice`), so a notice's live text changes only by a sentence that comes or goes while
    // its state stays the same, and a screen reader announces each sentence once. The stale
    // notice, the pivot table notice, the protection of the shown sheet, the conditional
    // formatting that the grid can leave out, the parts past a limit of the read, and a wait of
    // the `mode` prop stay mounted while the workbook is open (`statusView`).
    return () => {
      const view = statusView(snap.value, modeWaits.value, t);
      if (view.kind === 'strip')
        return (
          <div key="strip" class="xlsx-status-strip" dir={dir.value}>
            {view.refusal ? <Refusal text={view.refusal} /> : null}
            {view.notices.map(({ close, ...n }) => (
              <Notice
                key={n.id}
                on={n.on}
                short={n.short}
                pinned={n.pinned ? n.id : undefined}
                text={n.text}
                sentences={n.sentences}
                brief={n.brief}
                tone={n.tone}
                close={close?.label}
                onClose={() => {
                  if (close) editor.value?.dismissRowNotice(close.notice);
                  // The button goes with its notice, so the keyboard goes to the grid.
                  editor.value?.focus();
                }}
              />
            ))}
            <button
              type="button"
              class="xlsx-status-more"
              aria-label={t('status.details')}
              title={t('status.details')}
              aria-expanded="false"
              hidden
            >
              <ExpandIcon />
            </button>
          </div>
        );
      // Without a grid, the live region announced each refusal already, so it is plain text.
      return (
        <div class="xlsx-message" dir={dir.value}>
          <div role={view.role}>{view.text}</div>
          {view.refusals.map((text) => (
            <div key={text} class="xlsx-message-refusal">
              {text}
            </div>
          ))}
        </div>
      );
    };
  },
});
