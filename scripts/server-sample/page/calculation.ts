// The requests of the server calculation sample and the workbook that the editor shows. The
// workbook has manual calculation (`x:calcPr/@calcMode`, `CT_CalcPr`, ECMA-376 Part 1, 18.2.2;
// `ST_CalcMode`, 18.18.4), so an open evaluates nothing. Each total in the grid is the `x:v` that
// the shown file stores (18.3.1.96). Each quantity button requests one calculated workbook. The
// label of the sheet comes from B2 of that workbook, never from the request.
import type { XlsxEditorInstance } from '@xlsx-editor.dev/core/editor';
import { downloadBlob } from '../../../examples/vite/src/download.ts';

const API = '/api/calculation?quantity=';
const TIMEOUT_MS = 60_000;

/** The workbook in the grid. `b2` is the content of its B2. */
interface Sheet {
  readonly kind: 'stored' | 'calculated';
  readonly b2: string;
  readonly file: Blob;
}
/** One request. After `opening`, the grid no longer shows the earlier workbook. */
interface Run {
  readonly quantity: string;
  readonly control: AbortController;
  opening: boolean;
}
/** A failure with words for the user. */
class Fault extends Error {}

/** What the page shows about the sheet and the server. */
export interface View {
  readonly state: 'busy' | 'failed' | 'current' | 'stored';
  /** B2 of the sheet in the grid, or null when the grid shows none. */
  readonly b2: string | null;
  readonly tag: string;
  readonly message: string;
  /** The quantity that the server calculates, else the quantity of the sheet. */
  readonly choice: string | null;
  readonly canChoose: boolean;
  readonly canReset: boolean;
  readonly canDownload: boolean;
}

export const OPENING: View = {
  state: 'busy',
  b2: null,
  tag: 'Opening',
  message: 'Opening the stored sheet…',
  choice: null,
  canChoose: false,
  canReset: false,
  canDownload: false,
};

export interface Calculation {
  /** Requests the workbook with `quantity` in B2. */
  choose(quantity: string): void;
  /** Shows the stored workbook again. */
  reset(): void;
  /** Downloads the shown workbook, only while it is the result of the last request. */
  download(): void;
  /** Stop observing the grid and discard any pending result when the editor closes. */
  dispose(): void;
}

async function request(quantity: string, signal: AbortSignal): Promise<Blob> {
  const response = await fetch(API + encodeURIComponent(quantity), {
    cache: 'no-store',
    signal: AbortSignal.any([signal, AbortSignal.timeout(TIMEOUT_MS)]),
  });
  if (response.status === 429 || response.status === 503)
    throw new Fault('The server is busy. Wait a moment, then try again.');
  if (response.status === 401 || response.status === 403)
    throw new Fault('Access expired. Reload the page and try again.');
  const type = response.headers.get('content-type')?.split(';')[0]?.trim().toLowerCase();
  if (!response.ok || type !== 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    throw new Fault('The server did not return a workbook. Try again.');
  return response.blob();
}

/** Opens the stored workbook in `editor`. `show` gets each change of the view. */
export function startCalculation(
  editor: XlsxEditorInstance,
  grid: HTMLElement,
  show: (view: View) => void
): Calculation {
  let shown: Sheet | null = null;
  let stored: Sheet | null = null;
  let run: Run | null = null;
  let problem = '';
  let fitted = 1;
  let fittedFor = '';

  const isCurrent = () => !run && !problem && shown !== null;

  // The selected cell can stay in column B while the window shrinks. Keep column D visible too,
  // until the user sets another zoom. A message or a total that changes only the height of the grid
  // must not change the zoom, so each window size fits once.
  function fitSheet(): void {
    const { status, zoom } = editor.snapshot();
    const size = `${window.innerWidth}x${window.innerHeight}`;
    if (!grid.clientWidth || status !== 'ready' || zoom !== fitted || size === fittedFor) return;
    fittedFor = size;
    const fit = Math.min(grid.clientWidth / 310, grid.clientHeight / 120);
    editor.setZoom(Math.max(0.75, Math.min(1, fit)));
    fitted = editor.snapshot().zoom;
  }

  /** Get a workbook and show it. The grid keeps the earlier workbook until the new one arrives. */
  async function open(quantity: string): Promise<void> {
    if (run?.opening) return;
    run?.control.abort();
    const mine: Run = { quantity, control: new AbortController(), opening: false };
    run = mine;
    problem = '';
    render();
    try {
      const isStored = quantity === 'stored';
      const file = (isStored && stored?.file) || (await request(quantity, mine.control.signal));
      const bytes = await file.arrayBuffer();
      if (run !== mine) return;
      // From here no other request starts, so this workbook is the one that the grid shows.
      // A load removes the formula bar and the footer, so the grid takes their focus.
      const focused = grid.parentElement?.contains(document.activeElement);
      const selected = editor.snapshot().selectionRef;
      const zoom = shown ? editor.snapshot().zoom : fitted;
      mine.opening = true;
      shown = null;
      render();
      const opened = await editor.load(bytes);
      if (run !== mine) return;
      if (opened.status !== 'ready') throw new Fault('The workbook did not open. Try again.');
      editor.setZoom(zoom);
      const b2 = editor.selectReference('B2').ok
        ? editor.snapshot().activeCell?.content
        : undefined;
      // `stale` covers `@fullCalcOnLoad` (18.2.2 and 18.3.1.79) and a formula with no stored result.
      if (b2 === undefined || (!isStored && (b2 !== quantity || editor.snapshot().stale))) {
        editor.close();
        throw new Fault(`The server did not confirm the totals for B2 = ${quantity}. Try again.`);
      }
      if (selected && selected !== 'B2') editor.selectReference(selected);
      if (focused) editor.focus();
      shown = { kind: isStored ? 'stored' : 'calculated', b2, file };
      if (isStored) stored = shown;
    } catch (cause) {
      if (run !== mine) return;
      if (cause instanceof Fault) problem = cause.message;
      else if (cause instanceof DOMException && cause.name === 'TimeoutError')
        problem = 'The server took too long. Try again.';
      else problem = 'The server is not available. Check the connection, then try again.';
    }
    if (run !== mine) return;
    run = null;
    render();
  }

  /** What the state line says: the state, its short name, and one explanation. */
  function status(): readonly [state: View['state'], tag: string, message: string] {
    const earlier = shown ? ` The sheet has earlier totals for B2 = ${shown.b2}.` : '';
    if (run?.quantity === 'stored') return ['busy', 'Opening', OPENING.message];
    if (run?.opening) return ['busy', 'Opening', `Opening the result for B2 = ${run.quantity}…`];
    if (run)
      return ['busy', 'Calculating', `The server is calculating B2 = ${run.quantity}.${earlier}`];
    if (problem) return ['failed', 'Failed', problem + earlier];
    if (!shown) return ['busy', 'Opening', OPENING.message];
    if (shown.kind === 'calculated')
      return ['current', 'Calculated', 'D4 updated. Recalculate after editing the saved copy.'];
    return ['stored', 'Stored', 'Choose a quantity to update the total in D4.'];
  }

  function render(): void {
    const [state, tag, message] = status();
    show({
      state,
      b2: shown?.b2 ?? null,
      tag,
      message,
      choice: run?.quantity ?? shown?.b2 ?? null,
      canChoose: !run?.opening,
      canReset: !run?.opening && !(shown?.kind === 'stored' && isCurrent()),
      canDownload: shown?.kind === 'calculated' && isCurrent(),
    });
  }

  const observer = new ResizeObserver(fitSheet);
  observer.observe(grid);
  void open('stored');
  return {
    dispose() {
      observer.disconnect();
      run?.control.abort();
      run = null;
      stored = shown = null;
    },
    choose(quantity) {
      if (run?.quantity !== quantity) void open(quantity);
    },
    reset() {
      if (!(shown?.kind === 'stored' && isCurrent())) void open('stored');
    },
    download() {
      if (shown?.kind === 'calculated' && isCurrent())
        downloadBlob(shown.file, `Items-B2-${shown.b2}.xlsx`);
    },
  };
}
