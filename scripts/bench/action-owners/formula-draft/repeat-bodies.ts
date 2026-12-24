// The bodies of the checks of the repeated references and of Control+E (`repeat-cases.ts`). They act
// as those of `bodies.ts` do.

import type { Rig } from './bodies.ts';

/** `Control+Shift+E` as the arguments of `Rig.keys`. `more` holds one more modifier. */
function chord(keys: string, more: KeyboardEventInit = {}): readonly [string, KeyboardEventInit] {
  const parts = keys.split('+');
  const key = parts.pop()!;
  return [key, { ctrlKey: parts.includes('Control'), shiftKey: parts.includes('Shift'), ...more }];
}

/** The input of `swap` in a check of a guard. A read-only check runs in edit mode for it instead. */
const swapped = (r: Rig) => r.fault === 'swap' && r.check.state === 'active';

/** Send one key to the bar, and read whether a listener took it and the text of the bar. */
async function press(r: Rig, keys: string, more?: KeyboardEventInit) {
  return [(await r.key(...chord(keys, more))).taken, r.bar().value];
}

/** Type a formula with a repeated reference in the bar, and select its first reference. */
async function repeated(r: Rig) {
  await r.typed('D2', '=B1*C1+B1');
  // A read-only field shows no formula of its own, so there is no reference to select.
  if (!r.bar().readOnly) r.bar().setSelectionRange(1, 3);
  document.dispatchEvent(new Event('selectionchange'));
}

type Body = (r: Rig) => Promise<Record<string, unknown>>;
export const REPEAT_BODIES: Readonly<Record<string, Body>> = {
  async 'repeat.pick'(r) {
    await repeated(r);
    const cost = r.meter();
    const sent = [await press(r, r.check.arg, { altKey: swapped(r) })];
    const asked = cost();
    await r.click('B3');
    return { ...r.seen(), sent, asked, picked: r.bar().value, writes: cost().writes };
  },
  async 'repeat.stop'(r) {
    await repeated(r);
    if (!swapped(r)) await press(r, 'Shift+F2');
    await r.click('B3');
    const picked = r.bar().value;
    // In view mode the press gave the grid the keyboard.
    if (r.bar().readOnly) r.bar().focus();
    const { taken } = await r.key('Escape');
    return { ...r.seen(), picked, taken };
  },
  async 'repeat.release'(r) {
    // A closed expression can be canceled as a whole.
    await r.typed('D2', swapped(r) ? '=' : '=SUM(');
    const cost = r.meter();
    await r.drag('B2', 'C4');
    r.pointer('pointerup', 'C4');
    const picked = r.bar().value;
    const { taken } = await r.key('Escape');
    const restored = r.seen();
    const help = r.help();
    await r.key('Escape');
    const canceled = restored.editing && !r.seen().editing;
    return { ...restored, picked, taken, help, canceled, writes: cost().writes };
  },
  async 'repeat.visit'(r) {
    await r.typed('D2', '=SUM(');
    const cost = r.meter();
    const { taken } = await r.key('PageDown', { altKey: !swapped(r) });
    return { ...r.seen(), sheet: r.e.snapshot().activeSheet, taken, writes: cost().writes };
  },
  async 'repeat.switch'(r) {
    await r.typed('D2', '=SUM(');
    const cost = r.meter();
    const sent: unknown[] = [];
    for (const key of ['ArrowLeft', 'Control+e', 'ArrowDown', 'Control+e', 'ArrowDown'])
      sent.push(await press(r, key, { altKey: swapped(r) && key === 'Control+e' }));
    return { ...r.seen(), sent, writes: cost().writes };
  },
  async 'repeat.cell'(r) {
    const [text, keys] = r.check.arg.split(',') as [string, string];
    r.e.select({ row: 1, col: 3 });
    r.e.focus();
    await r.key(text[0]!);
    if (r.focus() === 'cell') await r.type(r.cell(), text.slice(1));
    const cost = r.meter();
    const sent = await r.keys(chord(keys), ['ArrowRight'], chord(keys), ['ArrowRight']);
    return { ...r.seen(), sent, writes: cost().writes };
  },
  async 'repeat.plain'(r) {
    await r.typedInCell('D2', swapped(r) ? '=1' : '12');
    const cost = r.meter();
    const sent = await r.keys(chord('Control+e'), ['ArrowRight']);
    return { ...r.seen(), sent, writes: cost().writes };
  },
};
