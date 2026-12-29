import { expect, test } from 'bun:test';
import {
  awaitsAnswer,
  describeAction,
  describeCommand,
  dismissQuestion,
  endQuestion,
  keptReason,
  notApplied,
  recovery,
  savedNotice,
} from './page/recovery';
import type {
  ConnectionCommand,
  ConnectionOp,
  ConnectionPhase,
  ConnectionStatus,
} from '../../packages/core/src/editor/connection/types';

const view = (phase: ConnectionPhase, error: ConnectionStatus['error'] = null) => ({
  connection: { phase, error },
  mirror: 'in-step' as const,
  ended: null,
});
test('terminal sessions never offer a retry even if the transport is still open or down', () => {
  for (const state of ['open', 'down', 'closed'] as const) {
    const denied = recovery(view('unauthorized', 'revoked'), { state });
    expect(denied?.retry).toBeNull();
    expect(denied?.reason).toContain('Access ended');
    expect(recovery({ ...view('online'), mirror: 'diverged' }, { state })?.retry).toBeNull();
    expect(recovery(view('disposed'), { state })?.retry).toBeNull();
  }
});
test('a live channel recovers by resync, a lost channel by explicit retry', () => {
  const uncertain = view('resync-required', 'closed');
  expect(recovery(uncertain, { state: 'open' })?.retry).toBe('resync');
  expect(recovery(uncertain, { state: 'down' })?.retry).toBe('connect');
  expect(recovery(view('offline'), { state: 'down', reason: 'capacity' })?.reason).toContain(
    'same pending edits'
  );
  expect(recovery(view('failed'), { state: 'open' })?.retry).toBe('resync');
  expect(recovery(view('online'), { state: 'open' })).toBeNull();
});
test('unconfirmed inputs retain type, formula text and position without rendering markup', () => {
  const command: ConnectionCommand = {
    kind: 'edit',
    selectionBefore: null,
    selectionAfter: null,
    ops: [
      {
        op: 'setCellValue',
        sheet: 'Items',
        ref: 'B2',
        value: { type: 'string', value: '<b>seven</b>' },
      },
      { op: 'setCellValue', sheet: 'Items', ref: 'D2', value: { type: 'formula', text: 'B2*C2' } },
    ],
  };
  expect(describeCommand(command, 0)).toEqual({
    count: 2,
    target: 'Items!B2 · Text',
    input: '<b>seven</b>',
  });
  expect(describeCommand(command, 1)).toEqual({ count: 2, target: 'Items!D2', input: '=B2*C2' });
  expect(describeCommand({ kind: 'undo' }, 0).target).toBe('Undo');
  expect(describeCommand({ kind: 'redo' }, 0).target).toBe('Redo');
});
test('success still warns about old results and any retained edit', () => {
  const message = 'Saved. Some results are out of date.';
  expect(savedNotice(message, 2, 0)).toBe(message);
  const warning = savedNotice(message, 2, 1);
  expect(warning).toContain(message);
  expect(warning).toContain('revision 2');
  expect(warning).toContain('Review the edits below');
});

const command = (...ops: ConnectionOp[]): ConnectionCommand => ({
  kind: 'edit',
  selectionBefore: null,
  selectionAfter: null,
  ops,
});
const cell = (value: Extract<ConnectionOp, { op: 'setCellValue' }>['value']): ConnectionOp => ({
  op: 'setCellValue',
  sheet: 'Items',
  ref: 'B2',
  value,
});
const number = cell({ type: 'number', value: 4 });
const one = command(number);

test('a definite refusal is never called uncertain, and an unknown outcome never a refusal', () => {
  expect(notApplied('write-capacity')).toBe(true);
  expect(keptReason('write-capacity', one)).toContain('did not apply');
  expect(keptReason('store-refused', one)).toContain('did not apply');
  for (const reason of ['request-expired', 'generation-changed', 'retry-exhausted']) {
    expect(notApplied(reason)).toBe(false);
    expect(keptReason(reason, one)).toContain('might have applied');
  }
  // The writer applied this edit, but the editor could not show it.
  expect(notApplied('not-mirrored')).toBe(false);
  expect(keptReason('not-mirrored', one)).toBe('Kept for review · not mirrored');
});
test('the advice after a refusal for room fits the refused step', () => {
  const advice = (c: ConnectionCommand) => keptReason('write-capacity', c);
  const many = advice(command(number, number));
  expect(many).toContain('fewer cells at a time');
  expect(many).toContain('If one cell does not fit, the session is full.');
  expect(many).toContain('Select Calculate, then Save copy.');
  // One text or formula can be shorter. No other single step can.
  for (const value of [
    { type: 'string', value: 'long' },
    { type: 'formula', text: 'A1' },
  ] as const)
    expect(advice(command(cell(value)))).toContain(
      'Try a shorter text or save the confirmed changes'
    );
  const clear: ConnectionOp = { op: 'clearValues', sheet: 'Items', ref: 'A1:C9' };
  for (const step of [one, command(clear), { kind: 'undo' }, { kind: 'redo' }] as const) {
    expect(advice(step)).toContain('Select Calculate, then Save copy.');
    expect(advice(step)).toContain('starts with the original workbook.');
    expect(advice(step)).not.toContain('Try');
  }
  // A step that waited behind the refused edit was never sent.
  expect(notApplied('history-base-changed')).toBe(true);
  expect(keptReason('history-base-changed', { kind: 'undo' })).toContain('was not sent');
});
test('the page waits for an answer after a problem or a lost connection with an edit', () => {
  expect(awaitsAnswer(false, false, false, 0)).toBe(false);
  expect(awaitsAnswer(false, false, false, 1)).toBe(true);
  expect(awaitsAnswer(false, true, false, 0)).toBe(true);
  // An automatic or a manual reconnect keeps the panel until the session is online.
  expect(awaitsAnswer(true, false, false, 0)).toBe(true);
  expect(awaitsAnswer(true, false, true, 1)).toBe(false);
  expect(awaitsAnswer(false, false, true, 1)).toBe(false);
});
test('the question at the end names what the session loses', () => {
  const none = { pending: [], saving: false, unconfirmed: [] };
  const refused = { ...none, unconfirmed: [{ reason: 'write-capacity' }] };
  expect(endQuestion(none, false)).toBeNull();
  expect(endQuestion(none, true)).toContain('the open draft?');
  expect(endQuestion(refused, false)).not.toContain('might have applied');
  expect(endQuestion(refused, true)).toContain('the open draft and the edits');
  const unknown = { ...none, unconfirmed: [...refused.unconfirmed, { reason: 'request-expired' }] };
  expect(endQuestion(unknown, false)).toContain('might have applied');
  expect(endQuestion({ ...refused, saving: true }, false)).toContain('might have applied');
  const queued = { ...none, pending: [{ state: 'queued' as const }] };
  expect(endQuestion(queued, false)).toContain('the edits that wait to be sent');
  expect(endQuestion(queued, false)).not.toContain('might have applied');
  const sent = { ...none, pending: [{ state: 'in-flight' as const }] };
  expect(endQuestion(sent, false)).toContain('might have applied');
});

test('the question before a dismissal names the action and the cells', () => {
  const at = (ref: string, sheet = 'Items', value = 1): ConnectionOp => ({
    op: 'setCellValue',
    sheet,
    ref,
    value: { type: 'number', value },
  });
  expect(describeAction(one)).toBe('Enter 4 in Items!B2');
  expect(describeAction(command(cell({ type: 'formula', text: 'A1' })))).toBe(
    'Enter =A1 in Items!B2'
  );
  // A digit that is text differs from the number.
  expect(describeAction(command(cell({ type: 'string', value: '4' })))).toBe(
    'Enter the text "4" in Items!B2'
  );
  expect(describeAction(command(cell({ type: 'empty' })))).toBe('Clear contents of Items!B2');
  expect(describeAction({ kind: 'undo' })).toBe('Undo one step');
  expect(describeAction({ kind: 'redo' })).toBe('Redo one step');
  // A block joins. A gap, another shape and another sheet stay apart.
  const block = ['C3', 'B2', 'C2', 'B3', 'E2', 'B5'].map((ref) => at(ref));
  expect(describeAction(command(...block, at('A1', 'Q1, Q2')))).toBe(
    "Enter 7 values in Items!B2:C3, E2, B5; 'Q1, Q2'!A1"
  );
  expect(
    describeAction(command(at('A1'), { op: 'clearValues', sheet: 'Items', ref: 'B1:B9' }))
  ).toBe('Enter 1 in Items!A1\nClear contents of Items!B1:B9');
  const apart = Array.from({ length: 10 }, (_, i) => at('A' + (2 * i + 1)));
  expect(describeAction(command(...apart))).toEndWith('A13, A15 and 2 more ranges');
  expect(describeAction(command(...apart.slice(1)))).toEndWith('A17 and 1 more range');
});
test('text from the file cannot add a line, reorder or flood the question', () => {
  const forged = '<b>7</b>\n\nKeep\u2028it\u202e' + 'x'.repeat(200);
  const question = dismissQuestion(
    'edit 1 of 1',
    'write-capacity',
    command({
      op: 'setCellValue',
      sheet: "It's\n\u202eJuly",
      ref: 'B2',
      value: { type: 'string', value: forged },
    })
  );
  const lines = question.split('\n');
  expect(lines).toHaveLength(5);
  expect(lines[0]).toBe('Dismiss refused edit 1 of 1?');
  expect(lines[2]).toStartWith('Enter the text "<b>7</b> Keep itxx');
  expect(lines[2]).toEndWith("x…\" in 'It''s July'!B2");
  expect(question).not.toMatch(/[\u2028\u202e]/);
  expect(lines[4]).toBe(
    'The server did not apply this edit. This removes only the local copy. It does not change the workbook.'
  );
});
test('the question keeps an unknown outcome apart from a refusal', () => {
  const unknown = dismissQuestion('edit 2 of 3', 'request-expired', one);
  expect(unknown).toStartWith('Dismiss unconfirmed edit 2 of 3?');
  expect(unknown).toContain('might have applied');
  // The writer applied this edit, so neither statement fits.
  expect(dismissQuestion('edit 1 of 1', 'not-mirrored', one)).not.toMatch(/apply|applied/);
});
