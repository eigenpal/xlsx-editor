// The executed checks of the number format dialog routes (change `workbook-action-performance`,
// tasks 1.3 and 5.3): the Apply button (`click@button.xlsx-dialog__button>apply`) and the double
// click on a listed code (`dblclick@select.xlsx-dialog__list>inline`) of the React and Vue
// dialogs, in the `editable` and `read-only` states. Each case opens the dialog through the real
// toolbar (the number format list and its "More number formats" item), presses the route with a
// real pointer in headless Chromium, and reads the outcome through independent evidence: the
// saved bytes (`read.ts`), the content revision, and the listener work of the page. The baseline
// of the bytes, the revision and the listener work is taken before the dialog opens, so the
// whole transition counts: the opening, the input, a switch to view mode and the press. The
// expected observation of each case, and of each control, is fixed here before any run.
//
// The generated workbook, by ECMA-376 Part 1 (Transitional schema `sml.xsd`):
// - A1 is an `x:c` (18.3.1.4, `CT_Cell`) of type `n` with the value `x:v` (18.3.1.96,
//   `ST_Xstring`) `1234.5` and cell format 0: an `x:xf` (18.8.45, `CT_Xf`) of `x:cellXfs`
//   (18.8.10, `CT_CellXfs`) whose `@numFmtId` 0 is the built-in `General` (18.8.30): no
//   `x:numFmt` names it.
// - B1 is a number with cell format 1, whose `@numFmtId` is 164.
// - `x:numFmts` (18.8.31, `CT_NumFmts`) holds two custom codes, 164 `0.000` and 165 `#,##0.0`
//   (`x:numFmt`, 18.8.30, `CT_NumFmt`, `@numFmtId` and `@formatCode`). The dialog lists both.
//
// The expectations, against the bytes before the dialog opened:
// - `editable`, Apply of the typed code `0.0000`: one revision, one `change` event, the dialog
//   closes, and A1 takes a new cell format with the new custom code 166. The new `x:xf` keeps
//   every other attribute of format 0 and adds `@applyNumberFormat` 1: the format of the cell,
//   not of its cell style, applies (18.8.45; the store writes the flag when the record differs
//   from the style's). Every cell keeps its type and value, and B1 keeps its format.
// - `editable`, double click on the listed `#,##0.0`: the same, with the custom code 165 reused,
//   so `x:numFmts` keeps its two codes.
// - `read-only` (`mode` `view`, `XlsxEditorInstance.setMode`): the dialog is open with the same
//   input when the host switches to view mode. The dialog closes, so the route has no control to
//   press, and the "More number formats" opener is no longer reachable. The revision, the
//   events and the bytes stay as they were before the dialog opened. This is the refusal of the
//   disabled `number.custom` slot (`numberFormatDialogCurrent`).
//
// Each control breaks the route or the state on purpose, in the page only, never in the editor
// source. It states its own exact observation (`faultOf`), which differs from the route's.

import { createHash } from 'node:crypto';
import type { Adapter, SubjectState } from '../../action-inventory/index.ts';
import { buildXlsx, c, row } from '../../../fixtures/builder.ts';

/** The owner name: every check ID starts with it. */
export const OWNER = 'format-dialog';

/** The adapters, in run order: one adapter's browser and page server at a time. */
export const ADAPTERS = ['react', 'vue'] as const;
export type DialogAdapter = (typeof ADAPTERS)[number];

/** The states of the dialog routes in the inventory. */
export const STATES = ['editable', 'read-only'] as const;
export type DialogState = (typeof STATES)[number];

/** The route of a case: the Apply button, or the double click on a listed code. */
export type Flow = 'apply' | 'list';

/** A deliberate fault of a control row. It changes the page or the harness, never the source. */
export type Fault = 'absent-consumer' | 'wrong-outcome' | 'mode-kept';

/** The inventory route of each adapter and flow. */
export function routeId(adapter: DialogAdapter, flow: Flow): string {
  return flow === 'apply'
    ? `pointer:${adapter}/NumberFormatDialog:click@button.xlsx-dialog__button>apply`
    : `pointer:${adapter}/NumberFormatDialog:dblclick@select.xlsx-dialog__list>inline`;
}

/** One covered route, as the inventory must list it. */
export interface Site {
  /** A constant label for errors. It names no path. */
  readonly label: string;
  readonly kind: 'route';
  readonly adapters: readonly Adapter[];
  readonly states: readonly SubjectState[];
}

/** The fixed routes, with the kind, adapters and states that the inventory must give each. */
export const SITES: Readonly<Record<string, Site>> = Object.fromEntries(
  ADAPTERS.flatMap((adapter) =>
    (['apply', 'list'] as const).map((flow) => [
      routeId(adapter, flow),
      {
        label: `format-dialog.site.${adapter}.${flow}`,
        kind: 'route',
        adapters: [adapter],
        states: [...STATES],
      } satisfies Site,
    ])
  )
);

/** The cell that every case formats, and the other cells that must not change. */
export const TARGET = 'A1';
export const CELLS = ['A1', 'B1'] as const;
/** The code that the Apply cases type: no built-in code and no code of the workbook. */
export const TYPED_CODE = '0.0000';
/** The listed code that the double click cases pick: the second option, custom code 165. */
export const LISTED_CODE = '#,##0.0';
export const LISTED_INDEX = 1;

/** The generated workbook. Each build gives the same bytes. */
export function dialogWorkbook(): Uint8Array {
  return buildXlsx({
    sheets: [{ name: 'Data', rows: row(1, [c('A1', 1234.5), c('B1', 2, { s: 1 })]) }],
    styles: {
      numFmts: [
        '<numFmt numFmtId="164" formatCode="0.000"/>',
        '<numFmt numFmtId="165" formatCode="#,##0.0"/>',
      ],
      cellXfs: [
        '<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>',
      ],
    },
  });
}

/**
 * What a case observed, as plain values, from the baseline before the dialog opened: the outcome
 * code, the revision and listener work, the dialog and the opener at the end, and the exact
 * content and style of the saved bytes.
 */
export interface Observation {
  readonly code: string;
  /** Whether the route's control was in the page to press. */
  readonly dispatched: boolean;
  readonly revisionDelta: number;
  readonly changeEvents: number;
  readonly rejectionEvents: number;
  readonly dialogOpen: boolean;
  /**
   * Whether the "More number formats" opener could open the dialog at the end; null when the
   * dialog is still open, so the opener is not read.
   */
  readonly openerEnabled: boolean | null;
  /** The `@numFmtId` of the target's cell format at the end. */
  readonly targetNumFmtId: number;
  /** Its custom code, or null for a built-in id. */
  readonly targetCode: string | null;
  /** Every other attribute and child of the target's `x:xf` (`XfRead.rest`). */
  readonly targetXf: string;
  readonly numFmtDelta: number;
  readonly cellXfDelta: number;
  /** Whether every cell, the target too, kept its type, formula, value and inline string. */
  readonly contentSame: boolean;
  /** Whether every cell but the target kept its whole cell format and its code. */
  readonly othersFormatSame: boolean;
  /** Whether the saved bytes equal those before the dialog opened. */
  readonly bytesSame: boolean;
  /** The refusal code of the snapshot at the end, or null. */
  readonly refusal: string | null;
}

/** The cell format record of format 0 and of the records that the cases write, but `@numFmtId`. */
export const XF_PLAIN = 'borderId=0;fillId=0;fontId=0;xfId=0|';
export const XF_NUMBER = 'applyNumberFormat=1;borderId=0;fillId=0;fontId=0;xfId=0|';
/** Bold on A1: a new font 1 (`x:b`, 18.8.2), with `@applyFont` 1. */
export const XF_BOLD = 'applyFont=1;borderId=0;fillId=0;fontId=1;xfId=0|';

/** One case. */
export interface DialogCase {
  readonly check: string;
  readonly flow: Flow;
  readonly state: DialogState;
  readonly control: Fault | null;
}

/** The read-only refusal: nothing to press, and nothing changed since before the dialog. */
const DISABLED = {
  code: 'disabled',
  dispatched: false,
  revisionDelta: 0,
  changeEvents: 0,
  rejectionEvents: 0,
  dialogOpen: false,
  openerEnabled: false,
  targetNumFmtId: 0,
  targetCode: null,
  targetXf: XF_PLAIN,
  numFmtDelta: 0,
  cellXfDelta: 0,
  contentSame: true,
  othersFormatSame: true,
  bytesSame: true,
  refusal: null,
} satisfies Observation;

/** The applied outcome of a flow: the new code 166, or the listed code 165 reused. */
const APPLIED: Readonly<Record<Flow, Observation>> = {
  apply: {
    code: 'applied',
    dispatched: true,
    revisionDelta: 1,
    changeEvents: 1,
    rejectionEvents: 0,
    dialogOpen: false,
    openerEnabled: true,
    targetNumFmtId: 166,
    targetCode: TYPED_CODE,
    targetXf: XF_NUMBER,
    numFmtDelta: 1,
    cellXfDelta: 1,
    contentSame: true,
    othersFormatSame: true,
    bytesSame: false,
    refusal: null,
  },
  list: {
    code: 'applied',
    dispatched: true,
    revisionDelta: 1,
    changeEvents: 1,
    rejectionEvents: 0,
    dialogOpen: false,
    openerEnabled: true,
    targetNumFmtId: 165,
    targetCode: LISTED_CODE,
    targetXf: XF_NUMBER,
    numFmtDelta: 0,
    cellXfDelta: 1,
    contentSame: true,
    othersFormatSame: true,
    bytesSame: false,
    refusal: null,
  },
};

/** The expected observation of a case: for a control, the route's correct outcome. */
export function expectedOf(k: DialogCase): Observation {
  return k.state === 'read-only' ? DISABLED : APPLIED[k.flow];
}

/**
 * The exact observation that shows the fault of a control, written before the run. A control
 * passes only when every field equals it:
 * - `absent-consumer`: the Apply press reaches no handler (a capture listener stops it). The
 *   dialog stays open, so the opener is not read, and nothing changes.
 * - `wrong-outcome`: the double click reaches a consumer that sets bold on A1 through the
 *   instance API instead of the dialog's command. One revision with a new font and cell format,
 *   no new code, and the dialog stays open: the selection and the slot still hold.
 * - `mode-kept`: the harness omits the switch to view mode, so the read-only case runs in edit
 *   mode, and the Apply applies the typed code.
 */
const FAULTS: Readonly<Record<Fault, Observation>> = {
  'absent-consumer': {
    ...DISABLED,
    code: 'no-effect',
    dispatched: true,
    dialogOpen: true,
    openerEnabled: null,
  },
  'wrong-outcome': {
    ...DISABLED,
    code: 'wrong-change',
    dispatched: true,
    revisionDelta: 1,
    changeEvents: 1,
    dialogOpen: true,
    openerEnabled: null,
    targetXf: XF_BOLD,
    cellXfDelta: 1,
    bytesSame: false,
  },
  'mode-kept': APPLIED.apply,
};

/** The exact observation of a control's fault, or null for a route case. */
export function faultOf(k: DialogCase): Observation | null {
  return k.control ? FAULTS[k.control] : null;
}

/** The required cases: each flow in each state. */
export const ROUTE_CASES: readonly DialogCase[] = (['apply', 'list'] as const).flatMap((flow) =>
  STATES.map((state) => ({ check: `${OWNER}.${flow}.${state}`, flow, state, control: null }))
);

/** The controls of each adapter, in run order (`FAULTS`). */
export const CONTROL_CASES: readonly DialogCase[] = [
  {
    check: `${OWNER}.control.absent-consumer`,
    flow: 'apply',
    state: 'editable',
    control: 'absent-consumer',
  },
  {
    check: `${OWNER}.control.wrong-outcome`,
    flow: 'list',
    state: 'editable',
    control: 'wrong-outcome',
  },
  { check: `${OWNER}.control.mode-kept`, flow: 'apply', state: 'read-only', control: 'mode-kept' },
];

export const ALL_CASES: readonly DialogCase[] = [...ROUTE_CASES, ...CONTROL_CASES];

/**
 * The input of a case: the code it types or the option it picks, the code that the route must
 * write, and whether it switches to view mode.
 */
export function inputOf(k: DialogCase) {
  return {
    typed: k.flow === 'apply' ? TYPED_CODE : null,
    option: k.flow === 'list' ? LISTED_INDEX : null,
    code: k.flow === 'apply' ? TYPED_CODE : LISTED_CODE,
    toView: k.state === 'read-only' && k.control !== 'mode-kept',
  };
}

/** SHA-256 over the workbook bytes and the tokens of one case of one adapter. */
export function inputDigest(adapter: DialogAdapter, k: DialogCase, bytes = dialogWorkbook()) {
  const i = inputOf(k);
  const tokens = [
    adapter,
    k.state,
    k.check,
    k.flow,
    i.typed ?? '-',
    i.option === null ? '-' : String(i.option),
    i.toView ? 'to-view' : 'stay',
    'open-edit',
    'select-A1',
    'baseline-before-dialog',
    k.control ?? '-',
  ];
  const hash = createHash('sha256').update(bytes);
  for (const t of tokens) hash.update(`\u0000${t}`);
  return hash.digest('hex');
}

/** The facts that classify a dispatch (`classify`). */
export interface Facts {
  readonly dispatched: boolean;
  readonly revisionDelta: number;
  readonly changeEvents: number;
  readonly dialogOpen: boolean;
  readonly openerEnabled: boolean | null;
  readonly bytesSame: boolean;
  readonly contentSame: boolean;
  readonly othersFormatSame: boolean;
  /** Whether the target's code is the code that the case types or picks. */
  readonly targetIsCaseCode: boolean;
  /** Whether the target's record is format 0 with `@applyNumberFormat` 1 (`XF_NUMBER`). */
  readonly targetXfApplies: boolean;
}

/**
 * The outcome code of a dispatch. The code names the kind of result; the evidence compares the
 * whole observation, so a code alone never proves a case.
 * - `disabled`: nothing to press, the dialog closed, no reachable opener, and no change.
 * - `no-effect`: no change, with the dialog still open.
 * - `closed`: no change, with the dialog closed and an opener that could open it again.
 * - `duplicate`: the transition moved the revision, or sent `change`, more than once.
 * - `applied`: one revision and one `change`, the target holds the case's code in a record that
 *   applies it, every cell keeps its content, no other cell changed its format, and the dialog
 *   closed.
 * - `wrong-change`: any other change.
 */
export function classify(f: Facts): string {
  if (f.revisionDelta === 0 && f.changeEvents === 0 && f.bytesSame) {
    if (f.dialogOpen) return 'no-effect';
    return !f.dispatched && f.openerEnabled === false ? 'disabled' : 'closed';
  }
  if (f.revisionDelta > 1 || f.changeEvents > 1) return 'duplicate';
  if (
    f.revisionDelta === 1 &&
    f.changeEvents === 1 &&
    f.targetIsCaseCode &&
    f.targetXfApplies &&
    f.contentSame &&
    f.othersFormatSame &&
    !f.dialogOpen
  )
    return 'applied';
  return 'wrong-change';
}
