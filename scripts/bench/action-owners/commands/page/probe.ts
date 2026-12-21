// The probe of the command check pages. `mount-react.ts` and `mount-vue.ts` mount one adapter
// root with one site: the menu bar, the toolbar with no slots, or a control that binds
// `number.format` with `useEditorCommand`. The runner (`../browser-checks.ts`) drives the page
// through `window.__commands`, and presses keys with the real keyboard.
//
// The served command module calls `globalThis.__commandReads.read` at each wrapped call
// (`../instrument.ts`). The probe counts each call and returns its value. A test can select a
// stub (`fault`) that changes the value: the checks must then fail. A check run never selects one.
//
// Only fixed tokens, counts and booleans leave the page.

import type { ChromeSlotId, XlsxEditorInstance } from '@xlsx-editor.dev/core/editor';

export type CommandSite = 'menu' | 'toolbar' | 'hook';
/** A stub of one read, for the fault tests only. */
export type ReadFault = 'none' | 'styles-empty' | 'state-enabled';

export interface MountConfig {
  readonly bytes: readonly number[];
  readonly mode: 'edit' | 'view';
  readonly site: CommandSite;
  /** Whether the root gets `onSave`, which binds the save key. */
  readonly save: boolean;
  readonly fault: ReadFault;
}

/** What a page mount gets from the probe. */
export interface MountInput {
  readonly bytes: Uint8Array;
  readonly mode: 'edit' | 'view';
  readonly site: CommandSite;
  readonly onSave: ((bytes: Uint8Array, saved: { readonly revision: number }) => void) | null;
  readonly onReady: (editor: XlsxEditorInstance) => void;
  /** The control of the `hook` site stores its hook here. */
  readonly hook: { current: HookView | null };
}

/** The members of a bound slot that the probe reads, as both adapters give them. */
export interface HookView {
  execute(value?: string): boolean;
  enabled(): boolean;
}

/** The slot that the control of the `hook` site binds. */
export const HOOK_SLOT: ChromeSlotId = 'number.format';

/** One step of a case. `press` and `type` steps run in the runner, with the real keyboard. */
export type Step =
  | { readonly k: 'focusGrid' }
  | { readonly k: 'outside' }
  | { readonly k: 'reset' }
  | { readonly k: 'settle' }
  | { readonly k: 'select'; readonly col: 0 | 1 }
  | { readonly k: 'mode'; readonly mode: 'edit' | 'view' }
  | { readonly k: 'execute'; readonly value: string }
  | { readonly k: 'press'; readonly key: string }
  | { readonly k: 'type'; readonly text: string };

export interface CommandsPage {
  mount(config: MountConfig): Promise<boolean>;
  act(step: Step): Promise<string>;
  read(none: null): Promise<Record<string, number | boolean | string | null>>;
}

/** How long a `settle` step waits for a save to reach `onSave`. */
const SETTLE_MS = 1_500;
/** The first id of a number format that the workbook defines (Part 1, 18.8.30). */
const FIRST_CUSTOM_ID = 164;

const frame = (): Promise<void> =>
  new Promise((resolve) => requestAnimationFrame(() => setTimeout(resolve, 0)));

export function installCommands(mount: (host: HTMLElement, input: MountInput) => void): void {
  const host = document.getElementById('editor')!;
  const counts = { commands: 0, state: 0, styles: 0 };
  let fault: ReadFault = 'none';
  let editor: XlsxEditorInstance | null = null;
  let revision = 0;
  let saves = 0;
  let savedLatest: boolean | null = null;
  let savedPk: boolean | null = null;
  const hook: MountInput['hook'] = { current: null };

  (globalThis as { __commandReads?: unknown }).__commandReads = {
    read<V>(kind: string, value: V): V {
      if (kind === 'commands' || kind === 'state' || kind === 'styles') counts[kind] += 1;
      if (fault === 'state-enabled' && kind === 'state')
        return { ...(value as object), enabled: true } as V;
      if (fault === 'styles-empty' && kind === 'styles')
        return { ...(value as object), numFmts: new Map<number, string>() } as V;
      return value;
    },
  };

  const page: CommandsPage = {
    async mount(config) {
      fault = config.fault;
      let ready: () => void = () => undefined;
      const done = new Promise<void>((resolve) => (ready = resolve));
      mount(host, {
        bytes: new Uint8Array(config.bytes),
        mode: config.mode,
        site: config.site,
        onSave: config.save
          ? (bytes, saved) => {
              saves += 1;
              savedPk = bytes[0] === 0x50 && bytes[1] === 0x4b;
              savedLatest = saved.revision === editor?.snapshot().revision;
            }
          : null,
        onReady: (e) => {
          editor ??= e;
          ready();
        },
        hook,
      });
      await done;
      await frame();
      return editor?.snapshot().status === 'ready';
    },

    async act(step) {
      let out = 'done';
      switch (step.k) {
        case 'focusGrid':
          editor?.focus();
          out = String(!!host.ownerDocument.activeElement?.closest('.xlsx-surface'));
          break;
        case 'outside': {
          // A button of the page outside the editor takes the keyboard.
          const button = host.ownerDocument.createElement('button');
          button.type = 'button';
          button.textContent = 'Outside';
          host.ownerDocument.body.append(button);
          button.focus();
          out = String(host.ownerDocument.activeElement === button);
          break;
        }
        case 'reset':
          counts.commands = counts.state = counts.styles = 0;
          saves = 0;
          savedLatest = savedPk = null;
          revision = editor?.snapshot().revision ?? 0;
          break;
        case 'settle': {
          const end = performance.now() + SETTLE_MS;
          while (saves === 0 && performance.now() < end) await frame();
          out = saves > 0 ? 'saved' : 'none';
          break;
        }
        case 'select':
          out = String(editor?.select({ row: 0, col: step.col }) ?? false);
          break;
        case 'mode':
          out = String(editor?.setMode(step.mode) ?? false);
          break;
        case 'execute':
          out = hook.current ? String(hook.current.execute(step.value)) : 'no-hook';
          break;
        case 'press':
        case 'type':
          return 'runner';
      }
      await frame();
      return out;
    },

    async read() {
      await frame();
      await frame();
      const snapshot = editor?.snapshot() ?? null;
      const format = snapshot?.activeFormat?.numberFormat ?? null;
      return {
        commands: counts.commands,
        stateReads: counts.state,
        styleReads: counts.styles,
        saves,
        savedLatest,
        savedPk,
        edits: snapshot ? snapshot.revision - revision : null,
        editing: snapshot?.editing ?? null,
        content: snapshot?.activeCell?.content ?? null,
        refusal: snapshot?.refusal?.code ?? null,
        formatId: format?.id ?? null,
        formatCustom: format ? format.id >= FIRST_CUSTOM_ID : null,
        formatCode: format?.code ?? null,
        hookEnabled: hook.current ? hook.current.enabled() : null,
      };
    },
  };
  (window as unknown as { __commands: CommandsPage }).__commands = page;
}
