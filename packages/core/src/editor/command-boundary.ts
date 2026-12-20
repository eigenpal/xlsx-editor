// The command boundary of one editor: the listeners hear a state change only after the command
// that made it returns. A command is a call that enters the editor from outside: a public method
// of the editor or of the objects that it gives out (its cell editing, its modules), a DOM event
// of its surface, or a chrome function. A command can call other commands; the listeners hear
// once, after the outermost one returns, also when it throws. So no listener runs while a
// command is half done, and a command that a listener issues runs on the settled state, after
// the command that it heard. A listener hears the latest snapshot, never an older one, and its
// own commands are heard in the next round. The notification does not nest.
//
// A step that runs code of the host page through the DOM, such as the focus that a commit gives
// to the grid (`focusin` listeners), waits for the outermost command too (`afterCommand`). It
// runs when the command returns, before the listeners hear: so no code of the page runs between
// the commit of an open cell edit and the rest of the command, which then acts on the workbook,
// sheet and selection that it read.
//
// A step that tells the host page of what the command did, and that holds only while the state
// stays as the command left it, waits for the listeners too (`afterListeners`): the grid context
// menu request of a secondary press, which names the cells that the press selected.

import { reportListenerError } from '../store/store/listener-error.ts';

/**
 * The rounds of one notification, at most. A listener that answers each notification with a
 * change can loop for ever; the loop stops here, and the error goes to the host's error report.
 */
const MAX_ROUNDS = 1000;

/** The boundary of each object whose methods it guards (`guardCommands`), for `editorCommand`. */
const boundaries = new WeakMap<object, CommandBoundary>();

export class CommandBoundary {
  /** How many commands run now, one inside another. */
  #depth = 0;
  /** A notification waits for the outermost command. */
  #held = false;
  /**
   * A waiting notification puts back the state from before a load that did not replace the
   * workbook (`EditorListeners.notify`). Such a command (a failed pick) makes no other change
   * of the workbook; its refusal comes in the same round, so the whole round restores.
   */
  #restore = false;
  /** A round of the notification runs (`#settle`). */
  #telling = false;
  #flush: (restore: boolean) => void;
  #idle: (() => void) | null = null;
  #idling = false;
  /** The steps that wait for the outermost command (`after`). */
  readonly #after: (() => void)[] = [];
  /** The steps that wait for the listeners of the outermost command (`afterListeners`). */
  readonly #heard: (() => void)[] = [];

  /** `flush` tells the listeners, once for each round. */
  constructor(flush: (restore: boolean) => void) {
    this.#flush = flush;
  }

  /**
   * Tell the listeners through `tell`, and call `idle` after each outermost command, when the
   * listeners heard: the module host's notification and its waiting `dispose` calls.
   */
  around(tell: (notify: () => void) => void, idle: () => void): void {
    const flush = this.#flush;
    this.#flush = (restore) => tell(() => flush(restore));
    this.#idle = idle;
  }

  /** Whether a notification waits for the outermost command. */
  get waiting(): boolean {
    return this.#held;
  }

  /** Whether a notification waits or runs now: a module `dispose` waits for `idle`. */
  get settling(): boolean {
    return this.#held || this.#telling;
  }

  /** Run `command` inside the boundary; the listeners hear after the outermost command. */
  run<T>(command: () => T): T {
    this.#depth++;
    try {
      return command();
    } finally {
      if (--this.#depth === 0) this.#done();
    }
  }

  /**
   * Run `step` when the outermost command returns, before the listeners hear, or now when no
   * command runs. A command that the step issues is heard with the command before it.
   */
  after(step: () => void): void {
    if (this.#depth === 0) step();
    else this.#after.push(step);
  }

  /**
   * Run `step` when the outermost command returns and its listeners heard, or now when no command
   * runs. The step is a command of its own: the listeners hear its changes after it.
   */
  afterListeners(step: () => void): void {
    if (this.#depth === 0) step();
    else this.#heard.push(step);
  }

  /** Run the steps that wait, in order, each one as a part of the command that queued it. */
  #steps(): void {
    this.#depth++;
    try {
      for (let step = this.#after.shift(); step; step = this.#after.shift()) {
        try {
          step();
        } catch (error) {
          reportListenerError(error);
        }
      }
    } finally {
      this.#depth--;
    }
  }

  /** The outermost command returned: run its steps, tell the listeners, then call `idle`. */
  #done(): void {
    this.#steps();
    this.#settle();
    for (let step = this.#heard.shift(); step; step = this.#heard.shift()) {
      this.#depth++;
      try {
        step();
      } catch (error) {
        reportListenerError(error);
      } finally {
        this.#depth--;
      }
      this.#steps();
      this.#settle();
    }
    if (this.#idling || !this.#idle) return;
    this.#idling = true;
    try {
      this.#idle();
    } finally {
      this.#idling = false;
    }
  }

  /** A state changed: tell the listeners when the outermost command returns, or now. */
  notify(restore: boolean): void {
    this.run(() => {
      this.#held = true;
      this.#restore ||= restore;
    });
  }

  /** Tell the listeners, round by round, until no command of a listener changed the state. */
  #settle(): void {
    for (let round = 0; this.#held; round++) {
      const restore = this.#restore;
      this.#held = false;
      this.#restore = false;
      if (round === MAX_ROUNDS) {
        reportListenerError(new Error('The editor listeners change the editor in each round.'));
        return;
      }
      // The commands of the listeners wait for this round: the notification does not nest.
      this.#depth++;
      this.#telling = true;
      try {
        this.#flush(restore);
      } catch (error) {
        reportListenerError(error);
      } finally {
        this.#telling = false;
        this.#depth--;
      }
      // The steps of the commands of the listeners run before the next round.
      this.#steps();
    }
  }
}

/**
 * Run `step` when the outermost command of the boundary of `owner` returns, before its listeners
 * hear (`CommandBoundary.after`); now when `owner` has no boundary.
 */
export function afterCommand(owner: object, step: () => void): void {
  const boundary = boundaries.get(owner);
  if (boundary) boundary.after(step);
  else step();
}

/**
 * Run `step` when the outermost command of the boundary of `owner` returns and its listeners
 * heard (`CommandBoundary.afterListeners`); now when `owner` has no boundary.
 */
export function afterListeners(owner: object, step: () => void): void {
  const boundary = boundaries.get(owner);
  if (boundary) boundary.afterListeners(step);
  else step();
}

/**
 * Guard each method of each target with `boundary`: each call is a command. A method is a
 * function of a target's prototype chain; a field, a getter, and a setter stay as they are.
 */
export function guardCommands(boundary: CommandBoundary, ...targets: object[]): void {
  for (const target of targets) {
    boundaries.set(target, boundary);
    const names = new Set<string>();
    for (let p = Object.getPrototypeOf(target); p && p !== Object.prototype;) {
      for (const name of Object.getOwnPropertyNames(p)) names.add(name);
      p = Object.getPrototypeOf(p);
    }
    names.delete('constructor');
    for (const name of names) {
      if (Object.hasOwn(target, name)) continue;
      const method = methodOf(target, name);
      if (!method) continue;
      Object.defineProperty(target, name, {
        configurable: true,
        writable: true,
        value: (...args: unknown[]) => boundary.run(() => method.apply(target, args)),
      });
    }
  }
}

/** The method `name` of the prototype chain of `target`, or null for an accessor or a value. */
function methodOf(target: object, name: string): ((...args: unknown[]) => unknown) | null {
  for (let p = Object.getPrototypeOf(target); p && p !== Object.prototype;) {
    const d = Object.getOwnPropertyDescriptor(p, name);
    if (d) return typeof d.value === 'function' ? d.value : null;
    p = Object.getPrototypeOf(p);
  }
  return null;
}

/**
 * Run `command` as one command of `editor` (or of an object that `guardCommands` guards), for a
 * function that calls several of its commands, such as a toolbar command or a DOM event.
 */
export function editorCommand<T>(editor: object, command: () => T): T {
  const boundary = boundaries.get(editor);
  return boundary ? boundary.run(command) : command();
}
