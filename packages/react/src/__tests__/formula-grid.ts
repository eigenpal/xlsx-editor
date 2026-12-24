// Give the tests a fixed view and aim each press at a painted cell.
import { afterAll, beforeAll } from 'bun:test';

export function installFormulaGrid(): void {
  const SIZE = { clientWidth: 900, clientHeight: 400 };
  const dimensions = new Map<string, PropertyDescriptor | undefined>();
  beforeAll(() => {
    for (const [key, size] of Object.entries(SIZE)) {
      dimensions.set(key, Object.getOwnPropertyDescriptor(HTMLElement.prototype, key));
      Object.defineProperty(HTMLElement.prototype, key, {
        configurable: true,
        get(this: HTMLElement) {
          return this.classList.contains('xlsx-scroller') ? size : 0;
        },
      });
    }
  });
  afterAll(() => {
    for (const [key, descriptor] of dimensions) {
      if (descriptor) Object.defineProperty(HTMLElement.prototype, key, descriptor);
      else Reflect.deleteProperty(HTMLElement.prototype, key);
    }
    dimensions.clear();
  });
}

/** A pointer event at the middle of a cell of the painted grid. */
export function pointer(
  root: Element,
  type: string,
  col: number,
  line: number,
  buttons: number,
  init: PointerEventInit = {}
): void {
  const n = (el: Element | null, side: 'left' | 'top' | 'width' | 'height') =>
    Number.parseFloat((el as HTMLElement).style[side]);
  const heads = root.querySelector('.xlsx-column-heads')!;
  const lines = root.querySelector('.xlsx-row-heads')!;
  const colHead = heads.querySelector(`[data-col="${col}"]`);
  const rowHead = lines.querySelector(`[data-row="${line}"]`);
  root.querySelector('.xlsx-stage')!.dispatchEvent(
    new PointerEvent(type, {
      bubbles: true,
      cancelable: true,
      pointerId: 1,
      pointerType: 'mouse',
      button: type === 'pointermove' ? -1 : 0,
      buttons,
      clientX: n(heads, 'left') + n(colHead, 'left') + n(colHead, 'width') / 2,
      clientY: n(lines, 'top') + n(rowHead, 'top') + n(rowHead, 'height') / 2,
      ...init,
    })
  );
}
