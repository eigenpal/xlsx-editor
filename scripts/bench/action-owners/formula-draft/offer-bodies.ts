// The bodies of the adapter checks of the offer to add missing `)` characters (`offer-cases.ts`).
// Each one types a formula in the formula bar or in the cell editor of a mounted adapter, and
// presses Enter, which refuses it. Then it acts on the offer as a user does.

import { cellOf, settle, type Rig } from './bodies.ts';
import { OPEN_CALL, TWO_PLACES } from './offer-cases.ts';

const card = (r: Rig) => r.all('.xlsx-formula-menu-offer').length > 0;

/** `Mod+Enter*` as a key event: `Mod` holds Control, and the star is the repeat of a held key. */
const press = (r: Rig, chord: string, init: KeyboardEventInit = {}) => {
  const ctrlKey = chord.startsWith('Mod+');
  const repeat = chord.endsWith('*');
  const key = chord.slice(ctrlKey ? 4 : 0, repeat ? -1 : undefined);
  return r.key(key, { ctrlKey, repeat, ...init });
};

/**
 * Type `text` in the field of the check at D2, and press Enter, which refuses the formula and
 * leaves the workbook at its revision.
 */
async function refuse(r: Rig, field: string | undefined, text: string): Promise<void> {
  const before = r.e.snapshot().revision;
  if (field === 'cell') await r.typedInCell('D2', text);
  else await r.typed('D2', text);
  await press(r, 'Enter');
  const { editText, refusal, revision } = r.e.snapshot();
  if (editText !== text || refusal?.code !== 'unreadable-formula' || revision !== before)
    throw new Error('no refused formula');
}

/** A read-only check goes to view mode, which waits until the user cancels the refused edit. */
async function enterMode(r: Rig): Promise<void> {
  if (r.check.state !== 'read-only' || r.fault === 'swap') return;
  const before = r.e.snapshot().editText;
  if (r.e.setMode('view') || r.e.snapshot().editText !== before)
    throw new Error('view mode must keep the refused edit');
  r.e.cancelEdit();
  if (!r.e.setMode('view')) throw new Error('cannot enter view mode after cancellation');
  await r.stored('D2', 0, 0);
}

/** Send each key, and read whether a listener took it, the draft after it, and the offer. */
async function step(r: Rig, chord: string, init?: KeyboardEventInit) {
  const { taken } = await press(r, chord, init);
  return [taken, r.e.snapshot().editText, card(r)];
}

/** What D2 holds after the edit, as the formula bar shows it. */
async function storedText(r: Rig): Promise<string> {
  r.e.select(cellOf('D2'));
  await settle();
  return r.bar().value;
}

export const OFFER_BODIES: Readonly<Record<string, (r: Rig) => Promise<Record<string, unknown>>>> =
  {
    async 'offer.keys'(r) {
      const [field, keys = '', text = OPEN_CALL] = r.check.arg.split('|');
      const other = r.check.state === 'active' && r.fault === 'swap';
      await refuse(r, field, other ? TWO_PLACES : text);
      await enterMode(r);
      const cost = r.meter();
      const steps: unknown[] = [];
      for (const chord of keys.split(' ')) steps.push(await step(r, chord));
      const met = { ...r.seen(), steps, cost: cost(), writes: cost().writes };
      return met.editing ? met : { ...met, stored: await storedText(r) };
    },
    async 'offer.composing'(r) {
      await refuse(r, r.check.arg, OPEN_CALL);
      const cost = r.meter();
      const steps = [
        await step(r, 'Mod+Enter', { isComposing: r.fault !== 'swap' }),
        await step(r, 'Mod+Enter'),
      ];
      return { ...r.seen(), steps, writes: cost().writes };
    },
    async 'offer.press'(r) {
      const [field, name] = r.check.arg.split('|');
      await refuse(r, field, OPEN_CALL);
      const [button] = r.all(`.xlsx-formula-menu-${name}`);
      if (!button) throw new Error('no offer');
      await enterMode(r);
      const cost = r.meter();
      const { taken } = r.mouse('mousedown', button);
      r.mouse('click', button);
      await settle();
      const met = { ...r.seen(), taken, offered: card(r), cost: cost() };
      await r.type(field === 'cell' ? r.cell() : r.bar(), '*2');
      return { ...met, next: r.e.snapshot().editText, writes: cost().writes };
    },
  };
