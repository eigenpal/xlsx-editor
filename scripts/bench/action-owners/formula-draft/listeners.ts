// Counts one kind of listener in one window, by the module that adds it, and holds the two faults of
// a listener (`cases.ts`). A field and a window have listeners of the engine, of the adapter and of
// a framework for the same event, so the event alone does not name the one that a check is about.

import type { Fault } from './cases.ts';

/**
 * A kind of listener: its event, and the source file whose code adds it. With `on`, only a listener
 * on an element of that class counts, when the file adds one for the same event elsewhere too.
 */
export interface Watched {
  readonly type: string;
  readonly from: string;
  readonly on?: string;
}

/** The files that add a listener for another module, which is then the one that counts. */
const HELPERS: ReadonlySet<string> = new Set(['listeners.ts', 'grid-surface.ts']);

/** The source file whose code called, from the stack. */
function caller(): string {
  for (const frame of (new Error().stack ?? '').split('\n').slice(1)) {
    const file = /([\w.-]+\.tsx?)[:?]/.exec(frame)?.[1];
    if (file && !HELPERS.has(file)) return file;
  }
  return '';
}

/** Whether `target` can have a listener of the watched kind. */
const isOn = (target: EventTarget, { on }: Watched): boolean =>
  on === undefined || (target as Partial<Element>).classList?.contains(on) === true;

type Run = EventListenerOrEventListenerObject;
type Listen = (this: EventTarget, type: string, run: Run, options?: unknown) => void;
interface Methods {
  addEventListener: Listen;
  removeEventListener: Listen;
}

/** Watch every node of `doc` and its window until `restore`. */
export function watchListeners(doc: Document, watched: Watched, fault: Fault | null) {
  const view = doc.defaultView as unknown as EventTarget & Methods;
  const held = new Map<EventTarget, Map<Run, Run>>();
  const undo: (() => void)[] = [];
  let live = 0;
  let heard = 0;

  const wrap = (on: Methods) => {
    const { addEventListener: add, removeEventListener: remove } = on;
    const own = (['addEventListener', 'removeEventListener'] as const).map(
      (name) => [name, Object.getOwnPropertyDescriptor(on, name)] as const
    );
    const methods: Methods = {
      addEventListener(type, run, options) {
        const target = this ?? view;
        if (type !== watched.type || !isOn(target, watched) || caller() !== watched.from)
          return add.call(target, type, run, options);
        if (fault === 'deaf') return;
        const runs = held.get(target) ?? new Map<Run, Run>();
        held.set(target, runs);
        if (runs.has(run)) return;
        const counted = (event: Event) => {
          heard += 1;
          if (typeof run === 'function') run.call(target, event);
          else run.handleEvent(event);
        };
        runs.set(run, counted);
        live += 1;
        add.call(target, type, counted, options);
      },
      removeEventListener(type, run, options) {
        const target = this ?? view;
        const counted = type === watched.type ? held.get(target)?.get(run) : undefined;
        if (!counted) return remove.call(target, type, run, options);
        if (fault === 'keep') return;
        held.get(target)!.delete(run);
        live -= 1;
        remove.call(target, type, counted, options);
      },
    };
    for (const [name] of own)
      Object.defineProperty(on, name, {
        configurable: true,
        writable: true,
        value: methods[name],
      });
    undo.push(() => {
      // A listener that the fault kept must not hear the next check.
      for (const [target, runs] of held)
        for (const counted of runs.values())
          for (const capture of [false, true]) remove.call(target, watched.type, counted, capture);
      for (const [name, was] of own)
        if (was) Object.defineProperty(on, name, was);
        else Reflect.deleteProperty(on, name);
    });
  };
  // Every node takes the two methods from one prototype. The window has its own copies of them.
  let shared = Object.getPrototypeOf(doc) as object;
  while (!Object.hasOwn(shared, 'addEventListener'))
    shared = Object.getPrototypeOf(shared) as object;
  wrap(shared as Methods);
  wrap(view);

  return {
    /** The live listeners of the kind, and how often one of them ran. */
    live: () => live,
    heard: () => heard,
    restore() {
      for (const run of undo.reverse()) run();
    },
  };
}
