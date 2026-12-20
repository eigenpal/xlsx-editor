// Final observers must see the controller and editor release the same view.
import { test, expect } from 'bun:test';
import { connectedResultsOf } from '../../../../packages/core/src/editor/connected-editor.ts';
import { GEN } from '../../../../packages/core/src/editor/connection/__tests__/harness.ts';
import { book, loaded, RANGE } from './fixture.ts';
import { start, publish } from './subscription.ts';

for (const refused of [false, true])
  test('final view state after ' + (refused ? 'refusal' : 'publication'), async () => {
    const ends = ['disconnect', 'replace', 'destroy'] as const;
    const seen: unknown[] = [];
    for (const end of ends) {
      const { editor } = await loaded(book());
      try {
        const session = start(editor);
        publish(session, '12.25');
        const { connection, slot } = session;
        expect(connection.state().connection.view).toBe('current');
        if (refused) {
          expect(connection.setView('Items', RANGE).ok).toBe(true);
          connection.receive({
            kind: 'view-refused',
            viewId: 3,
            generation: GEN,
            revision: 1,
            code: 'unavailable',
          });
          expect(connection.state().connection).toMatchObject({
            view: 'failed',
            viewRefusal: 'unavailable',
          });
        }
        connection.subscribe(() => {
          const { phase, view, viewRefusal } = connection.state().connection;
          seen.push([end, phase, view, viewRefusal]);
        });
        if (end === 'disconnect') connection.disconnect();
        if (end === 'replace') await editor.load(book('other'));
        if (end === 'destroy') editor.destroy();
        expect(slot.controller.view()).toBeNull();
        expect(connectedResultsOf(editor)).toBeNull();
        expect(connection.state().connection.phase).toBe('disposed');
      } finally {
        editor.destroy();
      }
    }
    expect(seen).toEqual(ends.map((end) => [end, 'disposed', 'none', null]));
  });
