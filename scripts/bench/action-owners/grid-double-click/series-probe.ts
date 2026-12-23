// The child process of the click series checks (`series.ts`), which registers a global DOM:
//
//   bun scripts/bench/action-owners/grid-double-click/series-probe.ts react|vue
//
// Each case mounts the real adapter root over the workbook of `cases.ts`, and sends pointer and
// mouse events to the grid, as a browser sends them. This DOM lays nothing out, so the probe reads
// the place of a cell from the painted headings, and moves the grid by hand. The probe counts the
// calls of `DoublePress.close`. A fault changes the harness only, never the source.
//
// stdout: one JSON line, `SeriesOutput`. A case that cannot run gives the exit status 1.

import { spyOn } from 'bun:test';
import { DoublePress } from '../../../../packages/core/src/editor/double-press.ts';
import { mount, settle } from '../cell-text/probe.ts';
import { ADAPTERS, clickWorkbook, type ClickAdapter } from './cases.ts';
import {
  SERIES_CASES,
  type SeriesCase,
  type SeriesFault,
  type SeriesObservation,
  type SeriesOutput,
} from './series.ts';

interface Point {
  readonly clientX: number;
  readonly clientY: number;
}

const px = (v: string) => Number.parseFloat(v);

async function observe(
  adapter: ClickAdapter,
  k: SeriesCase,
  fault: SeriesFault | null
): Promise<SeriesObservation> {
  const root = await mount(adapter, clickWorkbook());
  if (!root) throw new Error('mount');
  const editor = root.editor()!;
  const { close } = DoublePress.prototype;
  const closes = spyOn(DoublePress.prototype, 'close').mockImplementation(function (
    this: DoublePress
  ) {
    if (fault !== 'kept') close.call(this);
  });
  try {
    const stage = document.querySelector<HTMLElement>('.xlsx-stage')!;
    const input = document.querySelector<HTMLTextAreaElement>('.xlsx-cell-editor')!;
    const rect = stage.getBoundingClientRect();
    let top = 0;
    stage.getBoundingClientRect = () => ({ ...rect, left: 0, top }) as DOMRect;
    /** The start and the size of the heading of a 0-based column or row, in the stage. */
    const line = (axis: 'col' | 'row', i: number) => {
      const { style, parentElement } = document.querySelector<HTMLElement>(
        `.xlsx-head[data-${axis}="${i}"]`
      )!;
      const box = parentElement!.style;
      return axis === 'col'
        ? { at: px(box.left) + px(style.left), size: px(style.width) }
        : { at: px(box.top) + px(style.top), size: px(style.height) };
    };
    const [b, row3, row4] = [line('col', 1), line('row', 2), line('row', 3)];
    const send = async (type: string, at: Point, detail: number) => {
      const Type = type.startsWith('pointer') ? PointerEvent : MouseEvent;
      const init = { bubbles: true, cancelable: true, button: 0, pointerId: 1, ...at, detail };
      stage.dispatchEvent(new Type(type, init));
      await settle(editor);
    };
    const press = async (at: Point) => {
      await send('pointerdown', at, 0);
      await send('pointerup', at, 0);
    };
    const click = async (at: Point, count: number) => {
      await press(at);
      await send('click', at, count);
      if (count === 2) await send('dblclick', at, count);
    };
    const seen = () => ({
      opened: input.isConnected && !input.hidden ? input.value : null,
      selection: editor.snapshot().selectionRef,
    });

    const b3 = { clientX: b.at + b.size / 2, clientY: row3.at + row3.size / 2 };
    await click(b3, 1);
    top += row3.size;
    await click(b3, 2);
    const start = seen();
    if (start.opened !== '302' || start.selection !== 'B3') throw new Error('double-click');
    closes.mockClear();

    const clientY = top + row4.at + row4.size / 2;
    const b4 = { clientX: b.at + b.size - 1, clientY };
    const c4 = { clientX: b.at + b.size + 1, clientY };
    for (const step of k.steps) {
      if (step === 'first') await click(b4, 1);
      else if (step === 'second') await click(c4, 2);
      else if (step === 'third') await click(c4, 3);
      else if (step === 'unmount') {
        if (fault !== 'stay') root.unmount();
      } else {
        await press(b3);
        if (fault === 'counted-first') await send('click', b3, 1);
        await send('click', b3, 3);
      }
    }
    const { opened, selection } = seen();
    const whole =
      opened !== null && input.selectionStart === 0 && input.selectionEnd === opened.length;
    return { closes: closes.mock.calls.length, opened, whole, selection };
  } finally {
    closes.mockRestore();
    root.unmount();
    document.body.replaceChildren();
  }
}

if (import.meta.main) {
  let status = 1;
  try {
    const adapter = ADAPTERS.find((a) => a === process.argv[2]);
    if (!adapter) throw new Error('adapter');
    const rows: [SeriesObservation, SeriesObservation][] = [];
    for (const k of SERIES_CASES)
      rows.push([await observe(adapter, k, null), await observe(adapter, k, k.fault)]);
    const line = JSON.stringify({ schema: 1, adapter, rows } satisfies SeriesOutput);
    await new Promise((done) => process.stdout.write(line + '\n', done));
    status = 0;
  } catch {
    console.error('A click series check did not run.');
  }
  // React and Vue can still hold scheduled work for the global DOM.
  process.exit(status);
}
