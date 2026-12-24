// The core checks of the drag of the control (`cases.ts`): the engine code over the elements that an
// adapter renders, in a window of its own, with no adapter and no global DOM. They run in the
// runner's own process on every call. A check that throws observes nothing.

import { Window } from 'happy-dom';
import { bindFormulaHeight } from '../../../../packages/core/src/editor/formula-height.ts';
import { watchListeners } from '../formula-draft/listeners.ts';
import { FROM, ROOM, TO, coreChecks, type Fault, type HeightCheck } from './cases.ts';
import type { HeightRow } from './index.ts';

const FILE = 'formula-height.ts';

function runCheck({ state }: HeightCheck, fault: Fault | null): unknown {
  const win = new Window({ width: 800, height: 600 });
  const doc = win.document as unknown as Document;
  const element = (name: string, className: string, parent: Element) => {
    const el = doc.createElement(name);
    el.className = className;
    parent.append(el);
    return el;
  };
  const root = element('div', 'xlsx-editor', doc.body);
  const bar = element('div', 'xlsx-formula-bar', root);
  const box = element('div', 'xlsx-cell-content-box', bar);
  const field = element('textarea', 'xlsx-cell-content', box);
  const handle = element('div', 'xlsx-formula-height', box);
  Object.defineProperty(element('div', 'xlsx-surface', root), 'clientHeight', { value: ROOM });
  const watched = watchListeners(
    doc,
    { type: 'keydown', from: FILE },
    fault === 'keep' ? 'keep' : null
  );
  try {
    if (fault === 'deaf')
      win.addEventListener('keydown', (e) => e.stopImmediatePropagation(), { capture: true });
    const pointer = (type: string, clientY: number) =>
      handle.dispatchEvent(
        new win.PointerEvent(type, {
          bubbles: true,
          pointerId: 1,
          isPrimary: true,
          pointerType: 'mouse',
          clientY,
        }) as unknown as Event
      );
    const drag = () => {
      pointer('pointerdown', FROM);
      pointer('pointermove', TO);
    };
    const escape = () => {
      const event = new win.KeyboardEvent('keydown', {
        key: 'Escape',
        bubbles: true,
        cancelable: true,
      });
      field.dispatchEvent(event as unknown as Event);
      return event.defaultPrevented;
    };
    bindFormulaHeight({}, null, handle);
    drag();
    if (state === 'inactive') pointer('pointerup', TO);
    if (state === 'disposed') bindFormulaHeight(null, handle, null);
    if (state === 'reopened') {
      pointer('pointercancel', TO);
      drag();
    }
    const live = watched.live();
    const taken = escape();
    return { live, taken, rows: Number(handle.getAttribute('aria-valuenow')) };
  } catch {
    return undefined;
  } finally {
    watched.restore();
    void win.happyDOM.close();
  }
}

export const runCoreChecks = (): HeightRow[] =>
  coreChecks().map((check) => ({
    check,
    actual: runCheck(check, null),
    faults: Object.fromEntries(check.faults.map((fault) => [fault, runCheck(check, fault)])),
  }));
