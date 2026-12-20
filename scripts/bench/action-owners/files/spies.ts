// Counters of live listeners for the `files` checks. Each spy wraps one subscribe function at
// run time, counts each subscription until its own unsubscribe runs, and puts the function back
// on `restore`. No tracked source changes. A spy with `leak` set gives an unsubscribe that does
// nothing: the harness-only fault of a listener that stays attached, which a check must detect.

import { WorkbookDocumentStore } from '../../../../packages/core/src/store/store/document-store.ts';
import type { XlsxEditorInstance } from '../../../../packages/core/src/editor/editor-instance.ts';

type Unsubscribe = () => void;

/** Count each subscription until its unsubscribe runs. `leak`: the unsubscribe does nothing. */
function counted(leak: boolean, onAdd: () => void, onRemove: () => void, off: Unsubscribe) {
  onAdd();
  let done = false;
  return () => {
    if (done || leak) return;
    done = true;
    onRemove();
    off();
  };
}

let storeSpyActive = false;

/** The live subscriptions of each document store while the spy is installed. */
export interface StoreSpy {
  live(store: object | null | undefined): number;
  restore(): void;
}

/**
 * Wrap `WorkbookDocumentStore.prototype.subscribe`. Only one spy may be installed at a time,
 * and only for the length of one awaited check: nothing else in the process runs between.
 */
export function installStoreSpy(leak = false): StoreSpy {
  if (storeSpyActive) throw new Error('a store spy is installed already');
  storeSpyActive = true;
  const proto = WorkbookDocumentStore.prototype;
  const original = proto.subscribe;
  const live = new WeakMap<object, number>();
  const add = (s: object, n: number) => live.set(s, (live.get(s) ?? 0) + n);
  proto.subscribe = function (this: WorkbookDocumentStore, listener) {
    const off = original.call(this, listener);
    return counted(
      leak,
      () => add(this, 1),
      () => add(this, -1),
      off
    );
  };
  return {
    live: (s) => (s ? (live.get(s) ?? 0) : 0),
    restore() {
      proto.subscribe = original;
      storeSpyActive = false;
    },
  };
}

/** The live `on` listeners of one editor, and the largest count since `resetPeak`. */
export interface OnSpy {
  readonly live: number;
  readonly peak: number;
  resetPeak(): void;
  restore(): void;
}

/** Wrap the `on` member of one editor instance. */
export function installOnSpy(editor: XlsxEditorInstance, leak = false): OnSpy {
  const target = editor as { on: XlsxEditorInstance['on'] };
  const original = target.on;
  let live = 0;
  let peak = 0;
  target.on = ((event, handler) => {
    const off = original(event, handler);
    return counted(
      leak,
      () => {
        live += 1;
        peak = Math.max(peak, live);
      },
      () => {
        live -= 1;
      },
      off
    );
  }) as XlsxEditorInstance['on'];
  return {
    get live() {
      return live;
    },
    get peak() {
      return peak;
    },
    resetPeak() {
      peak = live;
    },
    restore() {
      target.on = original;
    },
  };
}

/** A schedule for autosave that runs nothing: it counts arms and cancels, and keeps the last run. */
export function recordedSchedule() {
  const rec = {
    arms: 0,
    cancels: 0,
    last: null as (() => void) | null,
    schedule(run: () => void): () => void {
      rec.arms += 1;
      rec.last = run;
      return () => {
        rec.cancels += 1;
      };
    },
  };
  return rec;
}
