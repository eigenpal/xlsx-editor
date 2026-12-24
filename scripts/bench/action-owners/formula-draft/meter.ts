// The work of the events of a check, from the counters of the engine. A count is exact on every
// machine, and a time is not.

import type { XlsxEditorInstance } from '../../../../packages/core/src/editor/editor-instance.ts';
import { layoutWorkTestRecorder } from '../../../../packages/core/src/layout/sheet-layout.ts';
import { sheetIndexTestRecorder } from '../../../../packages/core/src/store/workbook/sheet-index.ts';
import { WINDOW_CELLS } from './cases.ts';

const indexWork = sheetIndexTestRecorder();
const layoutWork = layoutWorkTestRecorder();

/**
 * Count the store revisions from now on, and the work that runs inside each sent event: the full
 * index builds, and how many times over a layout looks up the cells of the window. A few look-ups of
 * the active cell round to 0. The paint of the next frame is not part of the event.
 */
export function createMeter(e: XlsxEditorInstance) {
  let [from, indexBuilds, lookups] = [0, 0, 0];
  return {
    start() {
      [from, indexBuilds, lookups] = [e.snapshot().revision ?? 0, 0, 0];
    },
    around<T>(run: () => T): T {
      indexWork.reset();
      layoutWork.reset();
      try {
        return run();
      } finally {
        indexBuilds += indexWork.builds;
        lookups += layoutWork.looked;
      }
    },
    read: () => ({
      writes: (e.snapshot().revision ?? 0) - from,
      indexBuilds,
      windows: Math.round(lookups / WINDOW_CELLS),
    }),
  };
}
