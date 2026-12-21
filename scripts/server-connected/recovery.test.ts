import { expect, test } from 'bun:test';
import { describeCommand, recovery, savedNotice } from './page/recovery';
import type {
  ConnectionCommand,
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
  expect(warning).toContain('unconfirmed');
});
