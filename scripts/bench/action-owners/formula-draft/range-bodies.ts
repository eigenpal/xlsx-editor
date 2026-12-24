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

/** The next row has numbers in B and C. Only the last press can insert the formula. */
async function column(r: Rig) {
  for (const n of [2, 3]) {
    const input = ['column.sum', 'column.press'].includes(r.check.body) ? '4' : '=B' + n + '*C' + n;
    if (!r.e.enterValue(input, cellOf('E' + n)).ok) throw new Error('no input');
  }
  await settle();
  await r.typed('E4', r.check.cut && r.fault === 'swap' ? '=B4' : '=');
  const button = r.all('.xlsx-formula-menu-take')[0];
  if (button) {
    const panel = button.closest<HTMLElement>('.xlsx-formula-menu')!;
    panel.getBoundingClientRect = () => new DOMRect(10, 10, 260, 100);
    button.getBoundingClientRect = () => new DOMRect(15, 15, 200, 32);
  }
  const hide = r.all('.xlsx-formula-menu-hide')[0];
  if (r.check.state === 'read-only' && r.fault !== 'swap') {
    r.e.cancelEdit();
    if (!r.e.setMode('view')) throw new Error('no view mode');
    r.e.focus();
    await settle();
  }
  const before = !!button?.isConnected;
  const cost = r.meter();
  const steps: boolean[] = [];
  if (['column.click', 'column.press', 'column.hide'].includes(r.check.body)) {
    const target = r.check.body === 'column.hide' ? hide : button;
    if (target) {
      r.mouse('mousedown', target);
      r.mouse('click', target);
    }
    await settle();
  } else if (r.check.body === 'column.escape') steps.push((await r.key('Escape')).taken);
  else {
    steps.push((await r.key('Tab')).taken);
    steps.push((await r.key('Tab', { repeat: true })).taken);
  }
  const { editText: text, editing, selectionRef: cell } = r.e.snapshot();
  return {
    before,
    after: !!button?.isConnected,
    text,
    editing,
    cell,
    focus: r.focus(),
    steps,
    ...cost(),
  };
}

export const RANGE_BODIES = {
  'column.sum': column,
  'column.press': column,
  'column.tab': column,
  'column.click': column,
  'column.hide': column,
  'column.escape': column,
  'row.amounts': range,
  'row.insert': range,
  'row.held': range,
};
