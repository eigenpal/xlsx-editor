// The session subscribes to a private controller. The probe follows that exact
// registration. It reads the size of the real listener set after release.
// Every hook spans a single synchronous call. No promise or timer runs inside it.
import {
  connectEditor,
  connectedResultsOf,
} from '../../../../packages/core/src/editor/connected-editor.ts';
import { ConnectionController } from '../../../../packages/core/src/editor/connection/controller.ts';
import {
  GEN,
  ManualScheduler,
  opened,
  page,
  receipt,
} from '../../../../packages/core/src/editor/connection/__tests__/harness.ts';
import type { ClientMessage } from '../../../../packages/core/src/editor/connection/types.ts';
import type { XlsxEditorInstance } from '../../../../packages/core/src/editor/editor-instance.ts';
import { B1, CURRENT, RANGE } from './fixture.ts';

type Listener = () => void;

function registration(
  controller: ConnectionController,
  subscribe: ConnectionController['subscribe'],
  listener: Listener
) {
  let owner: Set<unknown> | undefined;
  const add = Set.prototype.add;
  try {
    Set.prototype.add = function (this: Set<unknown>, value: unknown) {
      if (value === listener) owner = this;
      return add.call(this, value);
    };
    const stop = subscribe.call(controller, listener);
    if (!owner) throw new Error('registration');
    return { stop, owner };
  } finally {
    Set.prototype.add = add;
  }
}

export function start(editor: XlsxEditorInstance) {
  const scheduler = new ManualScheduler();
  const sent: ClientMessage[] = [];
  const registrationLog: {
    callback: Listener;
    owner: Set<unknown>;
    controller: ConnectionController;
  }[] = [];
  let callbacks = 0;
  let notices = 0;
  let ends = 0;
  const proto = ConnectionController.prototype;
  const prior = proto.subscribe;
  try {
    proto.subscribe = function (this: ConnectionController, listener: Listener) {
      const wrapped = () => {
        callbacks++;
        listener();
      };
      const { owner, stop } = registration(this, prior, wrapped);
      registrationLog.push({ callback: wrapped, owner, controller: this });
      return stop;
    };
    const connected = connectEditor(editor, {
      scheduler,
      transport: { send: (m) => sent.push(m) },
    });
    if (!connected.ok || registrationLog.length !== 1) throw new Error('connect');
    const { connection } = connected;
    const slot = registrationLog[0]!;
    connection.subscribe(() => {
      notices++;
      if (connection.state().ended) ends++;
    });
    return {
      slot,
      connection,
      scheduler,
      sent,
      counters: () => ({
        callbacks,
        notices,
        ends,
        sends: sent.length,
        timers: scheduler.timers.size,
      }),
    };
  } finally {
    proto.subscribe = prior;
  }
}

export type Session = ReturnType<typeof start>;

export function publish(session: Session, text: string) {
  const { connection } = session;
  connection.receive(opened(1));
  if (!connection.setView('Items', RANGE).ok) throw new Error('view');
  connection.receive({
    kind: 'calculation',
    generation: GEN,
    revision: 1,
    runId: 1,
    state: 'current',
  });
  connection.receive(page(2, 1, 1, 0, true, [{ ...CURRENT, text }]));
}

export function queue(editor: XlsxEditorInstance, session: Session) {
  const result = editor.enterValue('6', B1);
  const timers = [...session.scheduler.timers.values()];
  if (!result.ok || timers.length !== 1) throw new Error('pending');
  return timers[0]!.run;
}

export function stressRetired(session: Session, timer: Listener) {
  const { connection, slot, scheduler } = session;
  const saved = connection.state();
  let afterEnd = 0;
  const stop = connection.subscribe(() => {
    afterEnd++;
  });
  connection.receive(receipt(1, 1));
  connection.receive(page(2, 1, 1, 0, true, [{ ...CURRENT, text: '88' }]));
  connection.channelDown();
  connection.channelUp();
  connection.resync();
  timer();
  scheduler.advance(30_000);
  slot.callback();
  connection.disconnect();
  stop();
  return { afterEnd, stable: JSON.stringify(connection.state()) === JSON.stringify(saved) };
}

export function snapshot(editor: XlsxEditorInstance, session: Session) {
  const { slot, connection, sent } = session;
  const state = connection.state();
  const results = connectedResultsOf(editor);
  const snap = editor.snapshot();
  return {
    ...session.counters(),
    listeners: slot.owner.size,
    registered: slot.owner.has(slot.callback),
    phase: state.connection.phase,
    ended: state.ended,
    pending: state.pending.length,
    kept: state.unconfirmed.map((input) => input.inputId),
    revision: state.mirrorRevision,
    released: sent.flatMap((m) => (m.kind === 'release-view' ? [m.viewId] : [])),
    ack: sent.flatMap((m) => (m.kind === 'page-ack' ? [m.viewId] : [])),
    view: slot.controller.view()?.viewId ?? null,
    status: snap.status,
    edit: snap.revision,
    stale: snap.stale,
    current: results?.current ?? null,
    text: results?.cell('Items', 0, 0)?.text ?? null,
  };
}
