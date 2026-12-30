// The faults of the toolbar focus probe. A fault run mounts the same adapter with one small error
// in the text of its sources, such as a choice that leaves the "More" panel open. The module text
// changes in memory, in the fault process alone. No file changes, and the checked run loads the
// sources as they are. Each patch must find its text exactly once: a changed source fails the
// probe until its patch follows.

import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import type { BunPlugin } from 'bun';
import type { Host } from '../submenu/subjects.ts';

/**
 * Errors of the sources:
 * - `noPress`: the press of a part does nothing.
 * - `anyState`: a disabled part takes its press, and a disabled popup stays open.
 * - `commandCloses`: a command button returns the keyboard as a choice does.
 * - `keepPanel`: a choice returns the keyboard and leaves the panel open.
 * - `keepFocus`: a choice closes the panel and leaves the keyboard where it was.
 * - `forgetColor`: the color button does not keep the last color.
 * - `noOpener`: the dialog does not get the control that takes the keyboard back.
 * - `dialogKeepsPanel`: the dialog gives the keyboard to the grid and leaves the panel open.
 * - `noModal`: no dialog is above a popup. `anyModal`: each dialog of the page is.
 * - `noEscape`, `noOutside`: the listener does nothing.
 * - `passOn`: an Escape that closes a popup goes on to the grid.
 * - `bothClose`: one Escape closes the list and the panel that holds it.
 * - `keepListeners`: the listeners of a popup stay after its close.
 * - `earlyStop`: the listeners of a popup stop at once.
 * - `keepLast`: the cleanup of a menu leaves its last listener.
 * - `menuKeepsFocus`: a press closes a menu and does not give the keyboard to the grid.
 * - `triggerKeepsFocus`: a press on the button of a popup closes it and moves no focus.
 * - `barKeepsFocus`: a press on a bar leaves the keyboard on a button of the bars.
 * - `barTakesPopup`: a press on a bar takes the keyboard from an open popup too.
 * - `menuButtonKeepsFocus`: a press on the button of an open menu closes it and moves no focus.
 * - `noFollow`: a press or a hover on another menu of the bar moves no focus.
 * - `noRestore`: a dialog closes and moves no focus.
 * - `frameEarly`: a dialog cleans up at once.
 * - `anyStart`: a start of the dialog holds in each state of its slot. `noStart`: in none.
 *
 * Errors of the check itself, for a state that the sources only read:
 * - `modeKept`: the switch to view mode does not run.
 * - `keepOpen`: the dialog is open while the check needs it closed.
 */
export const SOURCE_FAULTS = [
  'noPress',
  'anyState',
  'commandCloses',
  'keepPanel',
  'keepFocus',
  'forgetColor',
  'noOpener',
  'dialogKeepsPanel',
  'noModal',
  'anyModal',
  'noEscape',
  'noOutside',
  'passOn',
  'bothClose',
  'keepListeners',
  'earlyStop',
  'keepLast',
  'menuKeepsFocus',
  'triggerKeepsFocus',
  'barKeepsFocus',
  'barTakesPopup',
  'menuButtonKeepsFocus',
  'noFollow',
  'noRestore',
  'frameEarly',
  'anyStart',
  'noStart',
] as const;
export const FAULTS = [...SOURCE_FAULTS, 'modeKept', 'keepOpen'] as const;
export type Fault = (typeof FAULTS)[number];

type Patch = readonly [from: string, to: string];
type Files = Readonly<Record<string, readonly Patch[]>>;

const CORE: Files = {
  'packages/core/src/editor/popup-escape.ts': [
    [
      'if (!dialog || dialog.contains(popup)) return false;',
      `if (!dialog || dialog.contains(popup) || fault('noModal')) return false;
  if (fault('anyModal')) return true;`,
    ],
    [
      `if (event.key !== 'Escape' || event.isComposing`,
      `if (fault('noEscape') || event.key !== 'Escape' || event.isComposing`,
    ],
    ['if (own) event.stopPropagation();', `if (own && !fault('passOn')) event.stopPropagation();`],
    [
      'if (options.skip?.(event)) return;',
      `if (!fault('bothClose') && options.skip?.(event)) return;`,
    ],
    [
      'const nodes = path.length > 0 ? path : [event.target];',
      `if (fault('noOutside')) return;
    const nodes = path.length > 0 ? path : [event.target];`,
    ],
    [
      'if (!root || !active || !root.querySelector',
      `if (fault('triggerKeepsFocus')) return;
  if (!root || !active || !root.querySelector`,
    ],
  ],
  'packages/core/src/editor/chrome-focus.ts': [
    [
      'if (!active?.matches(BAR_BUTTONS)',
      `if (fault('barKeepsFocus')) return;
  if (!active?.matches(BAR_BUTTONS)`,
    ],
    [
      `if (active.closest('[data-popup]') ||`,
      `if (fault('barTakesPopup')) return focusGrid();
  if (active.closest('[data-popup]') ||`,
    ],
  ],
  'packages/core/src/editor/popup-keys.ts': [
    [
      'if (focusGrid) focusGrid();\n  else trigger.focus();',
      `if (focusGrid) fault('menuButtonKeepsFocus') || focusGrid();
  else if (!fault('noFollow')) trigger.focus();`,
    ],
  ],
  'packages/core/src/editor/number-format-entry.ts': [
    [
      `  toolbarCommandState(editor.snapshot(), 'number.custom').enabled;`,
      `  !fault('noStart') &&
  (fault('anyStart') || toolbarCommandState(editor.snapshot(), 'number.custom').enabled);`,
    ],
  ],
};

/** The return of the keyboard to the grid, the same text in both adapters but for the editor. */
const slotPatches = (editor: string): readonly Patch[] => [
  [
    `closePanel?.();\n      focusOpenEdit(${editor});`,
    `if (!fault('keepPanel')) closePanel?.();\n      if (!fault('keepFocus')) focusOpenEdit(${editor});`,
  ],
];

/** The cleanup of an open menu, and its return of the keyboard, but for the editor. */
const menuPatches = (
  editor: string,
  cleanup: string,
  patched: (stop: string) => string
): readonly Patch[] => [
  [
    `focusGrid: () => focusOpenEdit(${editor})`,
    `focusGrid: () => fault('menuKeepsFocus') || focusOpenEdit(${editor})`,
  ],
  [
    cleanup,
    `const stopAll = () =>
      (fault('keepLast') ? stops.slice(0, -1) : stops).forEach((stop) => stop());
    if (fault('earlyStop')) stopAll();
    ${patched('stopAll')}`,
  ],
];

const HOST: Readonly<Record<Host, Files>> = {
  react: {
    'packages/react/src/menu/Menu.tsx': menuPatches(
      'editor',
      'return () => stops.forEach((stop) => stop());',
      (stop) => `return fault('keepListeners') ? undefined : ${stop};`
    ),
    'packages/react/src/toolbar/slot.tsx': slotPatches('editor'),
    'packages/react/src/toolbar/parts.tsx': [
      [
        'if (s.isEnabled) s.execute();\n      else e.preventDefault();',
        `if (fault('noPress')) return;
      if (s.isEnabled || fault('anyState')) s.execute();
      else e.preventDefault();
      if (fault('commandCloses')) s.focusGrid();`,
      ],
      [
        `closed: !s.isEnabled,
  });`,
        `closed: !s.isEnabled && !fault('anyState'),
  });`,
      ],
      [
        'const pick = (value: string) => {',
        `const pick = (value: string) => {
    if (fault('noPress')) return;`,
      ],
      [`closed: !s.isEnabled });`, `closed: !s.isEnabled && !fault('anyState') });`],
      [
        'const apply = (value: string) => {\n    popup.setOpen(false);\n    if (!s.isEnabled) return;',
        `const apply = (value: string) => {
    if (fault('noPress')) return;
    popup.setOpen(false);
    if (!s.isEnabled && !fault('anyState')) return;`,
      ],
      [
        'if (value !== clear) setLast(value);',
        `if (value !== clear && !fault('forgetColor')) setLast(value);`,
      ],
      [
        'if (!s.isEnabled) return;\n        const item = e.currentTarget;',
        `if (fault('noPress') || !s.isEnabled) return;\n        const item = e.currentTarget;`,
      ],
      [
        'isEnabled: s.isEnabled,',
        `isEnabled: !fault('noPress') && (s.isEnabled || fault('anyState')),`,
      ],
      [
        'if (!s.isEnabled) return;\n        close();',
        `if (fault('noPress') || !s.isEnabled) return;\n        close();`,
      ],
      [
        `usePopup('[role="menuitem"]', { closed: !rows.isEnabled });`,
        `usePopup('[role="menuitem"]', { closed: !rows.isEnabled && !fault('anyState') });`,
      ],
      [
        'if (s.isEnabled) popup.toggle();\n      }}\n      {...popupTriggerKeys',
        `if (s.isEnabled || fault('anyState')) popup.toggle();\n      }}\n      {...popupTriggerKeys`,
      ],
      [
        'if (s.isEnabled) popup.toggle();\n        }}\n        onKeyDown',
        `if (s.isEnabled || fault('anyState')) popup.toggle();\n        }}\n        onKeyDown`,
      ],
      [
        'if (rows.isEnabled) popup.toggle();',
        `if (rows.isEnabled || fault('anyState')) popup.toggle();`,
      ],
    ],
    'packages/react/src/toolbar/useDropdownClose.ts': [
      [
        'return () => {\n      stopPress();\n      stopEscape();\n      stopFocus();\n    };',
        `const stop = () => {
      stopPress();
      stopEscape();
      stopFocus();
    };
    if (fault('earlyStop')) stop();
    return fault('keepListeners') ? undefined : stop;`,
      ],
    ],
    'packages/react/src/dialog-frame.tsx': [
      [
        'return () => {\n      // Focus leaves the panel first',
        `const cleanup = () => {\n      // Focus leaves the panel first`,
      ],
      [
        'if (restoreRef.current) restoreRef.current(opener);',
        `if (fault('noRestore')) return;
      if (restoreRef.current) restoreRef.current(opener);`,
      ],
      [
        'else if (opener?.isConnected) opener.focus({ preventScroll: true });\n    };',
        `else if (opener?.isConnected) opener.focus({ preventScroll: true });
    };
    if (fault('frameEarly')) cleanup();
    return cleanup;`,
      ],
    ],
    'packages/react/src/toolbar/NumberFormatDialog.tsx': [
      ['(returnTo ?? opener);', `(fault('noOpener') ? null : (returnTo ?? opener));`],
      ['onGridFocus?.();', `if (!fault('dialogKeepsPanel')) onGridFocus?.();`],
    ],
  },
  vue: {
    'packages/vue/src/menu/Menu.tsx': menuPatches(
      'editor.value',
      'onCleanup(() => stops.forEach((stop) => stop()));',
      (stop) => `if (!fault('keepListeners')) onCleanup(${stop});`
    ),
    'packages/vue/src/toolbar/slot.tsx': slotPatches('editor.value'),
    'packages/vue/src/toolbar/parts.tsx': [
      [
        'if (s.isEnabled.value) s.execute();\n          else e.preventDefault();',
        `if (fault('noPress')) return;
          if (s.isEnabled.value || fault('anyState')) s.execute();
          else e.preventDefault();
          if (fault('commandCloses')) s.focusGrid();`,
      ],
      [
        `inline: props.layout === 'row',
      closed: () => !s.isEnabled.value,
    });
    const invalid`,
        `inline: props.layout === 'row',
      closed: () => !s.isEnabled.value && !fault('anyState'),
    });
    const invalid`,
      ],
      [
        'const pick = (value: string): void => {',
        `const pick = (value: string): void => {
      if (fault('noPress')) return;`,
      ],
      [
        `closed: () => !s.isEnabled.value,
    });
    const reasonId`,
        `closed: () => !s.isEnabled.value && !fault('anyState'),
    });
    const reasonId`,
      ],
      [
        'const apply = (value: string): void => {\n      popup.setOpen(false);\n      if (!s.isEnabled.value) return;',
        `const apply = (value: string): void => {
      if (fault('noPress')) return;
      popup.setOpen(false);
      if (!s.isEnabled.value && !fault('anyState')) return;`,
      ],
      [
        'if (value !== clear) last.value = value;',
        `if (value !== clear && !fault('forgetColor')) last.value = value;`,
      ],
      [
        'if (!s.isEnabled.value) return;\n            const item',
        `if (fault('noPress') || !s.isEnabled.value) return;\n            const item`,
      ],
      [
        'isEnabled: () => s.isEnabled.value,',
        `isEnabled: () => !fault('noPress') && (s.isEnabled.value || fault('anyState')),`,
      ],
      [
        'if (!s.isEnabled.value) return;\n            props.close();',
        `if (fault('noPress') || !s.isEnabled.value) return;\n            props.close();`,
      ],
      ['closed: () => !rows.', `closed: () => !fault('anyState') && !rows.`],
      [
        'if (s.isEnabled.value) popup.toggle();\n      }}\n      {...popupTriggerKeys',
        `if (s.isEnabled.value || fault('anyState')) popup.toggle();
      }}
      {...popupTriggerKeys`,
      ],
      [
        'if (s.isEnabled.value) popup.toggle();\n            }}\n            onKeydown',
        `if (s.isEnabled.value || fault('anyState')) popup.toggle();
            }}
            onKeydown`,
      ],
      [
        'rows.isEnabled.value && popup.toggle()',
        `(rows.isEnabled.value || fault('anyState')) && popup.toggle()`,
      ],
    ],
    'packages/vue/src/toolbar/useDropdownClose.ts': [
      [
        'onCleanup(() => {\n        stopPress();\n        stopEscape();\n        stopFocus();\n      });',
        `const stop = () => {
        stopPress();
        stopEscape();
        stopFocus();
      };
      if (fault('earlyStop')) stop();
      if (!fault('keepListeners')) onCleanup(stop);`,
      ],
    ],
    'packages/vue/src/dialog-frame.tsx': [
      ['onBeforeUnmount(() => {', 'const cleanup = () => {'],
      [
        'if (props.onRestoreFocus) props.onRestoreFocus(opener);',
        `if (fault('noRestore')) return;
      if (props.onRestoreFocus) props.onRestoreFocus(opener);`,
      ],
      [
        'else if (opener?.isConnected) opener.focus({ preventScroll: true });\n    });',
        `else if (opener?.isConnected) opener.focus({ preventScroll: true });
    };
    onMounted(() => {
      if (fault('frameEarly')) cleanup();
    });
    onBeforeUnmount(cleanup);`,
      ],
    ],
    'packages/vue/src/toolbar/NumberFormatDialog.tsx': [
      ['(props.returnTo ?? opener);', `(fault('noOpener') ? null : (props.returnTo ?? opener));`],
      ['props.onGridFocus?.();', `if (!fault('dialogKeepsPanel')) props.onGridFocus?.();`],
    ],
  },
};

const SWITCH = '__toolbarFocusFault';

/** Turn `fault` on in the patched modules, or every fault off. */
export function setFault(fault: Fault | null): void {
  (globalThis as Record<string, unknown>)[SWITCH] = fault;
}

/** The patched files of `host`, from the root of the repository. */
export const patchedFiles = (host: Host): string[] => Object.keys({ ...CORE, ...HOST[host] });

/** The text of `file` with its faults, each off until `setFault`. Throws on drift. */
export function patchSource(host: Host, file: string, text: string): string {
  const patches = { ...CORE, ...HOST[host] }[file];
  if (!patches) throw new Error('no fault for the source');
  let out = text;
  for (const [from, to] of patches) {
    const parts = out.split(from);
    if (parts.length !== 2) throw new Error('a toolbar focus fault does not match the source');
    out = parts.join(to);
  }
  return `${out}
function fault(name: string): boolean {
  return (globalThis as Record<string, unknown>).${SWITCH} === name;
}
`;
}

const ROOT = join(import.meta.dir, '../../../..');

/** Loads the patched files of `host` in place of the sources. Tells whether it loaded them all. */
export function faultPlugin(host: Host): { plugin: BunPlugin; loaded(): boolean } {
  const files = new Map(patchedFiles(host).map((file) => [join(ROOT, file), file]));
  const loaded = new Set<string>();
  const names = [...files.values()].map((f) => f.slice(f.lastIndexOf('/') + 1).replace('.', '\\.'));
  return {
    loaded: () => loaded.size === files.size,
    plugin: {
      name: 'toolbar-focus-faults',
      setup(build) {
        build.onLoad({ filter: new RegExp(`[\\\\/](?:${names.join('|')})$`) }, ({ path }) => {
          const file = files.get(path);
          const text = readFileSync(path, 'utf8');
          const loader = path.endsWith('.tsx') ? 'tsx' : 'ts';
          if (!file) return { contents: text, loader };
          loaded.add(file);
          return { contents: patchSource(host, file, text), loader };
        });
      },
    },
  };
}
