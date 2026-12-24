// Type in an empty cell below two amounts, then click the proposed range or take
// it with Tab. In view mode, neither the old button nor the key can change the file.

import { cellOf, settle, type Rig } from './bodies.ts';

async function range(r: Rig) {
  for (const ref of ['E2', 'E3']) {
    if (!r.e.enterValue('4', cellOf(ref)).ok) throw new Error('no input');
  }
  await settle();
  await r.typed('E4', r.check.cut && r.fault === 'swap' ? '=SUM(2,' : '=SUM(');
  const button = r.all('.xlsx-formula-help-range')[0];
  if (button) {
    const panel = button.closest<HTMLElement>('.xlsx-formula-menu')!;
    panel.getBoundingClientRect = () => new DOMRect(10, 10, 260, 100);
    button.getBoundingClientRect = () => new DOMRect(15, 15, 100, 18);
  }
  if (r.check.state === 'read-only' && r.fault !== 'swap') {
    r.e.cancelEdit();
    if (!r.e.setMode('view')) throw new Error('no view mode');
    r.e.focus();
    await settle();
  }
  const before = button?.isConnected ?? false;
  const cost = r.meter();
  const steps: boolean[] = [];
  if (r.check.body === 'row.amounts') {
    if (button) {
      r.mouse('mousedown', button);
      r.mouse('click', button);
    }
    await settle();
  } else {
    steps.push((await r.key('Tab')).taken);
    if (r.check.body === 'row.held') steps.push((await r.key('Tab', { repeat: true })).taken);
  }
  const { editText: text, editing, selectionRef: cell } = r.e.snapshot();
  return { before, text, cell, editing, steps, focus: r.focus(), ...cost() };
}

export const RANGE_BODIES = {
  'row.amounts': range,
  'row.insert': range,
  'row.held': range,
};
