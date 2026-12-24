// The child process of the refusal checks of each adapter (`lift-adapters.ts`), which registers a
// global DOM:
//
//   bun scripts/bench/action-owners/grid-double-click/lift-probe.ts react|vue
//
// Each case mounts the real adapter root over the workbook of `cases.ts`, with a visual viewport
// that counts its listeners. A fault changes the harness only, never the source.
//
// stdout: one JSON line, `RefusalOutput`. A case that cannot run gives the exit status 1.

import { mount, settle } from '../cell-text/probe.ts';
import { ADAPTERS, clickWorkbook, type ClickAdapter } from './cases.ts';
import {
  REFUSAL_CASES,
  type RefusalCase,
  type RefusalObservation,
  type RefusalOutput,
} from './lift-adapters.ts';

async function observe(
  adapter: ClickAdapter,
  k: RefusalCase,
  fault: RefusalCase['fault'] | null
): Promise<RefusalObservation> {
  const held = new Set<unknown>();
  const viewport = {
    offsetTop: 0,
    height: window.innerHeight,
    addEventListener: (type: string, run: unknown) => void held.add(`${type} ${String(run)}`),
    removeEventListener(type: string, run: unknown) {
      if (fault !== 'kept') held.delete(`${type} ${String(run)}`);
    },
  };
  Object.defineProperty(window, 'visualViewport', { configurable: true, value: viewport });
  const root = await mount(adapter, clickWorkbook());
  if (!root) throw new Error('mount');
  try {
    const editor = root.editor()!;
    const refusal = () => document.querySelector('.xlsx-refusal') !== null;
    editor.select({ row: 2, col: 1 });
    await settle(editor);
    if (held.size !== 0 || refusal()) throw new Error('start');
    // An extra closing parenthesis triggers a refusal without opening argument help.
    // Only the refusal should attach viewport listeners in this check.
    editor.beginEdit('=1+2)');
    if (editor.commitEdit().ok) throw new Error('commit');
    await settle(editor);
    if (!refusal()) throw new Error('refusal');
    const shown = held.size;
    if (k.step === 'cancel') editor.cancelEdit();
    else if (fault !== 'stay') root.unmount();
    await settle(editor);
    return { shown, after: held.size, refusal: refusal() };
  } finally {
    root.unmount();
    document.body.replaceChildren();
  }
}

if (import.meta.main) {
  let status = 1;
  try {
    const adapter = ADAPTERS.find((a) => a === process.argv[2]);
    if (!adapter) throw new Error('adapter');
    const rows: [RefusalObservation, RefusalObservation][] = [];
    for (const k of REFUSAL_CASES)
      rows.push([await observe(adapter, k, null), await observe(adapter, k, k.fault)]);
    const line = JSON.stringify({ schema: 1, adapter, rows } satisfies RefusalOutput);
    await new Promise((done) => process.stdout.write(line + '\n', done));
    status = 0;
  } catch {
    console.error('A refusal check did not run.');
  }
  // React and Vue can still hold scheduled work for the global DOM.
  process.exit(status);
}
