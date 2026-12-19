// The page side of the response observer: display and delay faults for the self-test, and the
// tracer of the instrumented profile. Each function runs in the page through `addInitScript`,
// before the demo's scripts, so it may use only its argument and browser globals. Nothing here
// changes the editor: the faults act on the page around it, as a broken display or a busy page
// would.
//
// The production profile installs no tracer. It installs a fault only in a self-test run, so a
// timed production run has no harness script in the page.
//
// No ECMA-376 subclause applies: these scripts act on the browser page, not on workbook content.

/** The display, delay and attribution faults of the self-test. */
export const FAULTS = [
  'caret-hidden',
  'glyph-clipped',
  'stale-suffix',
  'wrong-active-cell',
  'delayed-repaint',
  'blocked-input',
  'misattributed-continuation',
] as const;
export type Fault = (typeof FAULTS)[number];

/** The fault set-up that the page reads. */
export interface FaultConfig {
  readonly fault: Fault | null;
  /** A busy wait in each trigger keydown, in ms: the timing control. 0 for none. */
  readonly delayMs: number;
  /** The keys whose keydown triggers the fault or the delay. */
  readonly keys: readonly string[];
  /** How long a fault holds the page or the display, in ms. */
  readonly holdMs: number;
}

/** Installs the fault of `config` in the page. Runs in the page. */
export function installFaults(config: FaultConfig): void {
  const fault = config.fault;
  const triggers = new Set(config.keys);
  const busy = (ms: number) => {
    const end = performance.now() + ms;
    while (performance.now() < end) {
      // A busy wait: the page takes no input and paints nothing until it ends.
    }
  };
  const css = (text: string) => {
    const style = document.createElement('style');
    style.textContent = text;
    (document.head ?? document.documentElement).append(style);
    return style;
  };
  const editor = () => document.querySelector<HTMLTextAreaElement>('textarea.xlsx-cell-editor');
  if (fault === 'caret-hidden' || fault === 'glyph-clipped' || fault === 'wrong-active-cell') {
    const rule =
      fault === 'caret-hidden'
        ? 'caret-color: transparent !important;'
        : fault === 'glyph-clipped'
          ? 'max-width: 64px !important; min-width: 0 !important;'
          : 'transform: translateY(40px) !important;';
    document.addEventListener('DOMContentLoaded', () =>
      css(`textarea.xlsx-cell-editor { ${rule} }`)
    );
  }
  let fired = false;
  window.addEventListener(
    'keydown',
    (event) => {
      if (!triggers.has(event.key)) return;
      if (config.delayMs > 0) busy(config.delayMs);
      if (fault === 'delayed-repaint') {
        // The page takes the key at once, but the draft stays unseen for `holdMs`.
        const style = css(
          'textarea.xlsx-cell-editor { color: transparent !important; caret-color: transparent !important; }'
        );
        setTimeout(() => style.remove(), config.holdMs);
      }
      if (fault === 'blocked-input' && !fired) {
        // After the frame of this key, the page is busy, so the next key waits.
        fired = true;
        requestAnimationFrame(() => setTimeout(() => busy(config.holdMs), 0));
      }
      if (fault === 'stale-suffix' && !fired) {
        // The old suffix stays painted where it was, right of the new caret: a stale suffix over
        // a correct model.
        const input = editor();
        if (!input || input.hidden) return;
        fired = true;
        const style = getComputedStyle(input);
        const rect = input.getBoundingClientRect();
        const measure = document.createElement('canvas').getContext('2d')!;
        measure.font = style.font;
        // The new caret: after the old text before the caret and the typed character.
        const prefix = measure.measureText(
          input.value.slice(0, input.selectionStart ?? 0) + event.key
        ).width;
        const lead = parseFloat(style.borderLeftWidth) + parseFloat(style.paddingLeft);
        const ghost = document.createElement('div');
        ghost.textContent = input.value;
        Object.assign(ghost.style, {
          position: 'fixed',
          left: `${rect.left}px`,
          top: `${rect.top}px`,
          width: `${rect.width}px`,
          height: `${rect.height}px`,
          boxSizing: 'border-box',
          borderStyle: 'solid',
          borderColor: 'transparent',
          borderWidth: style.borderWidth,
          padding: style.padding,
          font: style.font,
          color: style.color,
          whiteSpace: 'pre',
          overflow: 'hidden',
          pointerEvents: 'none',
          zIndex: '2147483647',
          clipPath: `inset(0 0 0 ${lead + prefix + 3}px)`,
        });
        document.body.append(ghost);
      }
    },
    true
  );
}

/** The tracer set-up that the page reads. */
export interface TraceConfig {
  /** `cause` keeps the action that scheduled a callback. `latest` is the attribution fault. */
  readonly attribution: 'cause' | 'latest';
  /** The most callback records. Past it, the tracer counts losses and the run is incomplete. */
  readonly maxRecords: number;
}

/** One action that the tracer saw, on the page clock. */
export interface TracedAction {
  readonly id: number;
  readonly kind: string;
  /** `event.timeStamp` of the first event of the action. */
  readonly eventAt: number;
  readonly handlerAt: number;
  readonly acceptedAt: number | null;
  /**
   * The end of the last work of the action, an event listener or a deferred callback, or null
   * while a callback is outstanding. Never before `handlerAt` or `acceptedAt`.
   */
  readonly settledAt: number | null;
  readonly outstanding: number;
  /** The callbacks of each other action still outstanding when this action started. */
  readonly overlapping: Readonly<Record<string, number>>;
}

/** One deferred callback that the tracer saw. */
export interface TracedCallback {
  readonly api: 'timeout' | 'frame' | 'idle' | 'message';
  /** The action whose code scheduled it, or 0 for none. */
  readonly cause: number;
  /** The action that the tracer charged it to when it ran, or null when it never ran. */
  readonly ranAs: number | null;
  readonly scheduledAt: number;
  readonly ranAt: number | null;
  readonly held: boolean;
  readonly cancelled: boolean;
}

/** The record that the tracer keeps in the page. */
export interface TraceState {
  readonly actions: TracedAction[];
  readonly callbacks: TracedCallback[];
  readonly lost: number;
  readonly unattributed: number;
  readonly heldNow: number;
}

/**
 * Installs the tracer of the instrumented profile. Runs in the page. It charges each deferred
 * callback to the action whose code scheduled it, keeps that cause through nested callbacks, and
 * can hold the deferred callbacks of one action until the runner releases them. It never holds an
 * animation frame callback, so a hold never stops a paint.
 */
export function installTracer(config: TraceConfig): void {
  type Action = {
    id: number;
    kind: string;
    eventAt: number;
    handlerAt: number;
    acceptedAt: number | null;
    /** The last moment of work of the action: an event listener or a callback end. */
    lastAt: number;
    outstanding: number;
    overlapping: Record<string, number>;
  };
  type Callback = {
    api: 'timeout' | 'frame' | 'idle' | 'message';
    cause: number;
    ranAs: number | null;
    scheduledAt: number;
    ranAt: number | null;
    held: boolean;
    cancelled: boolean;
  };
  const w = window as unknown as Record<string, unknown>;
  const original = {
    setTimeout: window.setTimeout.bind(window),
    clearTimeout: window.clearTimeout.bind(window),
    raf: window.requestAnimationFrame.bind(window),
    caf: window.cancelAnimationFrame.bind(window),
    ric: (window.requestIdleCallback ?? null)?.bind(window) ?? null,
    cic: (window.cancelIdleCallback ?? null)?.bind(window) ?? null,
    channel: window.MessageChannel,
    post: MessagePort.prototype.postMessage,
  };
  const actions: Action[] = [];
  const callbacks: Callback[] = [];
  const byId = new Map<number, Action>();
  let lost = 0;
  let unattributed = 0;
  let current = 0;
  let latest = 0;
  let holdFor = 0;
  const held: (() => void)[] = [];
  // A reset at the start of the next task: an event's synchronous work belongs to its action.
  const reset = new original.channel();
  reset.port1.onmessage = () => {
    current = 0;
  };
  let keyAction = 0;
  const begin = (kind: string, event: Event) => {
    const id = actions.length + 1;
    const overlapping: Record<string, number> = {};
    for (const a of actions) if (a.outstanding > 0) overlapping[String(a.id)] = a.outstanding;
    const action: Action = {
      id,
      kind,
      eventAt: event.timeStamp,
      handlerAt: performance.now(),
      acceptedAt: null,
      lastAt: performance.now(),
      outstanding: 0,
      overlapping,
    };
    actions.push(action);
    byId.set(id, action);
    current = id;
    latest = id;
    original.post.call(reset.port2, null);
    return action;
  };
  const enter = (kind: string, event: Event) => {
    if (current === 0) begin(kind, event);
  };
  // A key sends its keydown and its text input in separate tasks: the text input of a key belongs
  // to the action of its keydown until the keyup.
  window.addEventListener(
    'keydown',
    (e) => {
      if (['Shift', 'Control', 'Alt', 'Meta'].includes(e.key)) return;
      keyAction = begin('key', e).id;
    },
    true
  );
  window.addEventListener('keyup', () => (keyAction = 0), true);
  window.addEventListener('compositionstart', (e) => begin('composition', e), true);
  window.addEventListener('compositionupdate', (e) => enter('composition', e), true);
  window.addEventListener(
    'beforeinput',
    (e) => {
      if (keyAction !== 0 && current === 0) {
        current = keyAction;
        original.post.call(reset.port2, null);
      } else enter('text', e);
    },
    true
  );
  window.addEventListener('wheel', (e) => (e.ctrlKey ? begin('zoom', e) : undefined), {
    capture: true,
    passive: true,
  });
  window.addEventListener(
    'input',
    () => {
      const a = byId.get(current);
      if (a && a.acceptedAt === null) a.acceptedAt = performance.now();
    },
    true
  );
  // After the editor's own listeners of each event, the action's work for that event has ended.
  // A listener that stops the event leaves the end at the capture time or a later callback.
  const touch = () => {
    const a = byId.get(current);
    if (a) a.lastAt = Math.max(a.lastAt, performance.now());
  };
  for (const type of [
    'keydown',
    'keypress',
    'beforeinput',
    'input',
    'keyup',
    'compositionstart',
    'compositionupdate',
    'compositionend',
    'wheel',
  ]) {
    window.addEventListener(type, touch, true);
    window.addEventListener(type, touch, { passive: true });
  }
  const track = (api: Callback['api']): Callback | null => {
    const action = byId.get(current);
    if (!action) unattributed += 1;
    if (callbacks.length >= config.maxRecords) {
      lost += 1;
      return null;
    }
    const record: Callback = {
      api,
      cause: current,
      ranAs: null,
      scheduledAt: performance.now(),
      ranAt: null,
      held: false,
      cancelled: false,
    };
    callbacks.push(record);
    return record;
  };
  const open = (cause: number) => {
    const a = byId.get(cause);
    if (a) a.outstanding += 1;
  };
  const close = (cause: number) => {
    const a = byId.get(cause);
    if (!a) return;
    a.outstanding -= 1;
    a.lastAt = Math.max(a.lastAt, performance.now());
  };
  /** The wrapped callback: runs under its cause, or waits in the hold. */
  const wrap = <A extends unknown[]>(api: Callback['api'], fn: (...args: A) => unknown) => {
    const cause = current;
    const record = track(api);
    open(cause);
    let done = false;
    const run = (self: unknown, args: A) => {
      if (done) return;
      done = true;
      const before = current;
      const charged = config.attribution === 'cause' ? cause : latest;
      current = charged;
      if (record) {
        record.ranAs = charged;
        record.ranAt = performance.now();
      }
      try {
        fn.apply(self, args);
      } finally {
        close(cause);
        queueMicrotask(() => (current = before));
      }
    };
    const call = function (this: unknown, ...args: A) {
      if (api !== 'frame' && holdFor !== 0 && cause === holdFor) {
        if (record) record.held = true;
        held.push(() => run(this, args));
        return;
      }
      run(this, args);
    };
    const cancel = () => {
      if (done) return;
      done = true;
      if (record) record.cancelled = true;
      close(cause);
    };
    return { call, cancel };
  };
  const timers = new Map<number, () => void>();
  w.setTimeout = (fn: unknown, ms?: number, ...rest: unknown[]) => {
    if (typeof fn !== 'function') return original.setTimeout(fn as TimerHandler, ms, ...rest);
    const c = wrap('timeout', fn as (...a: unknown[]) => unknown);
    const id = original.setTimeout(() => {
      timers.delete(id);
      c.call.apply(window, rest);
    }, ms);
    timers.set(id, c.cancel);
    return id;
  };
  w.clearTimeout = (id?: number) => {
    if (id !== undefined) timers.get(id)?.();
    if (id !== undefined) timers.delete(id);
    original.clearTimeout(id);
  };
  const frames = new Map<number, () => void>();
  w.requestAnimationFrame = (fn: FrameRequestCallback) => {
    const c = wrap('frame', fn);
    const id = original.raf((t) => {
      frames.delete(id);
      c.call.call(window, t);
    });
    frames.set(id, c.cancel);
    return id;
  };
  w.cancelAnimationFrame = (id: number) => {
    frames.get(id)?.();
    frames.delete(id);
    original.caf(id);
  };
  if (original.ric && original.cic) {
    const ric = original.ric;
    const cic = original.cic;
    const idle = new Map<number, () => void>();
    w.requestIdleCallback = (fn: IdleRequestCallback, options?: IdleRequestOptions) => {
      const c = wrap('idle', fn);
      const id = ric((d) => {
        idle.delete(id);
        c.call.call(window, d);
      }, options);
      idle.set(id, c.cancel);
      return id;
    };
    w.cancelIdleCallback = (id: number) => {
      idle.get(id)?.();
      idle.delete(id);
      cic(id);
    };
  }
  // A message channel delivers one message for each post, in order, to the other port.
  const peer = new WeakMap<MessagePort, MessagePort>();
  const queues = new WeakMap<MessagePort, { call: (e: MessageEvent) => void }[]>();
  w.MessageChannel = function MessageChannel(this: unknown) {
    const channel = new original.channel();
    peer.set(channel.port1, channel.port2);
    peer.set(channel.port2, channel.port1);
    const deliver = (port: MessagePort) => {
      let handler: ((e: MessageEvent) => unknown) | null = null;
      Object.defineProperty(port, 'onmessage', {
        configurable: true,
        get: () => handler,
        set: (fn: ((e: MessageEvent) => unknown) | null) => {
          handler = fn;
          // The original handler slot delivers to the wrapped call of the matching post.
          (Object.getPrototypeOf(port) as { __lookupSetter__(n: string): (v: unknown) => void })
            .__lookupSetter__('onmessage')
            .call(
              port,
              fn
                ? (e: MessageEvent) => {
                    const next = queues.get(port)?.shift();
                    if (next) next.call(e);
                    else fn.call(port, e);
                  }
                : null
            );
        },
      });
    };
    deliver(channel.port1);
    deliver(channel.port2);
    return channel;
  } as unknown as typeof MessageChannel;
  MessagePort.prototype.postMessage = function (this: MessagePort, ...args: unknown[]) {
    const other = peer.get(this);
    if (other) {
      const target = other;
      const c = wrap('message', (e: MessageEvent) => {
        const handler = (target as unknown as { onmessage: ((e: MessageEvent) => unknown) | null })
          .onmessage;
        handler?.call(target, e);
      });
      const queue = queues.get(other) ?? [];
      queue.push({ call: (e) => c.call(e) });
      queues.set(other, queue);
    }
    return (original.post as (...a: unknown[]) => void).apply(this, args);
  };
  w.__responseTrace = {
    state: (): unknown => ({
      actions: actions.map(({ lastAt, ...a }) => ({
        ...a,
        settledAt: a.outstanding === 0 ? lastAt : null,
        overlapping: { ...a.overlapping },
      })),
      callbacks: callbacks.map((c) => ({ ...c })),
      lost,
      unattributed,
      heldNow: held.length,
    }),
    /** Holds the deferred callbacks of the next action that starts, or of `id`. */
    hold: (id?: number) => {
      holdFor = id ?? actions.length + 1;
      return holdFor;
    },
    /** Runs every held callback in order, each in its own task, under its own cause. */
    release: () => {
      holdFor = 0;
      const all = held.splice(0);
      for (const run of all) original.setTimeout(run, 0);
      return all.length;
    },
  };
}

/**
 * The negative control of the cleanup check: when a file whose name starts with `large-` opens,
 * the page keeps a buffer of `bytes` that no release frees. Runs in the page.
 */
export function installRetainer(bytes: number): void {
  const kept: Uint8Array[] = [];
  (window as unknown as { __retained: Uint8Array[] }).__retained = kept;
  document.addEventListener(
    'change',
    (event) => {
      const input = event.target as HTMLInputElement | null;
      if (input?.type === 'file' && input.files?.[0]?.name.startsWith('large-'))
        kept.push(new Uint8Array(bytes).fill(1));
    },
    true
  );
}
