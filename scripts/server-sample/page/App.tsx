/** @jsxImportSource react */
// The page of the server calculation sample: the shell of the demo (`examples/vite/src/`) around
// a sheet that only the server changes. The editor stays in view mode, so it refuses each edit
// and its edit controls show that they are disabled. Open and Save are not in the menu bar or the
// toolbar: the page takes no file, and its one download is the checked result of the server.

import { useEffect, useRef, useState, useSyncExternalStore, type KeyboardEvent } from 'react';
import { XlsxEditor, type XlsxEditorInstance } from '@xlsx-editor.dev/react';
import { BrandLogo } from '../../../examples/vite/src/BrandLogo.tsx';
import { Icon } from '../../../examples/vite/src/icons.tsx';
import {
  initialTheme,
  rememberTheme,
  ThemeToggle,
  type Theme,
} from '../../../examples/vite/src/ThemeToggle.tsx';
import { Workbench } from '../../../examples/vite/src/Workbench.tsx';
import { OPENING, startCalculation, type Calculation } from './calculation.ts';

const QUANTITIES = ['0', '1', '2', '3', '4', '6', '10'];

// A very short window, such as a phone on its side, has no room for the toolbar and the total in
// D4. The toolbar is not rendered there, because F6 must not stop at a control that does not show.
const roomForToolbar = window.matchMedia(
  '(min-height: 501px), (min-width: 481px) and (min-height: 421px)'
);
const watchRoom = (changed: () => void) => {
  roomForToolbar.addEventListener('change', changed);
  return () => roomForToolbar.removeEventListener('change', changed);
};

/** A command button. `aria-disabled` keeps the focus on it while its command runs. */
const command = (enabled: boolean, run: () => void) => ({
  type: 'button' as const,
  'aria-disabled': !enabled,
  onMouseDown: (event: { preventDefault(): void }) => event.preventDefault(),
  // A held Enter repeats the click.
  onKeyDown: (event: KeyboardEvent) => {
    if (event.key === 'Enter' && event.repeat) event.preventDefault();
  },
  onClick: () => {
    if (enabled) run();
  },
});

export function App() {
  const [theme, setTheme] = useState<Theme>(() => initialTheme(window.location.search));
  const [view, setView] = useState(OPENING);
  const calculation = useRef<Calculation | null>(null);
  const editor = useRef<XlsxEditorInstance | null>(null);
  const strip = useRef<HTMLElement>(null);
  const hasToolbar = useSyncExternalStore(watchRoom, () => roomForToolbar.matches);

  const onReady = (instance: XlsxEditorInstance) => {
    const grid = document.querySelector<HTMLElement>('.xlsx-canvas');
    if (!grid) throw new Error('The page has no grid.');
    calculation.current?.dispose();
    editor.current = instance;
    calculation.current = startCalculation(instance, grid, setView);
  };

  // F6 and Shift+F6 move the focus among the regions of the editor. The page adds the quantity
  // strip to that cycle, between the footer and the menu bar.
  useEffect(() => {
    const onKey = (event: globalThis.KeyboardEvent) => {
      if (event.key !== 'F6' || event.ctrlKey || event.altKey || event.metaKey) return;
      const from = event.target instanceof Element ? event.target : null;
      if (from?.closest(event.shiftKey ? '[role="menubar"]' : '.xlsx-footer'))
        (
          strip.current?.querySelector<HTMLElement>('[aria-pressed="true"]') ??
          strip.current?.querySelector('button')
        )?.focus();
      else if (from === document.body) editor.current?.focus();
      else return;
      event.preventDefault();
      event.stopPropagation();
    };
    document.addEventListener('keydown', onKey, true);
    return () => {
      document.removeEventListener('keydown', onKey, true);
      calculation.current?.dispose();
      calculation.current = null;
      editor.current = null;
    };
  }, []);

  const reset = () => calculation.current?.reset();
  const download = () => calculation.current?.download();

  return (
    <XlsxEditor.Root mode="view" colorMode={theme} onReady={onReady}>
      <XlsxEditor.Viewport className="demo-root sample" label={false}>
        <header className="demo-topbar">
          <BrandLogo />
          <span className="demo-topbar__divider" />
          <div className="demo-file">
            <span className="demo-file__name">Items</span>
            <span className="demo-file__ext">.xlsx</span>
          </div>
          {/* The packaged Open adds a file input. A handler of the page replaces it. */}
          <XlsxEditor.Menu className="demo-menubar" onOpen={() => {}}>
            <XlsxEditor.Menu.File preset={false}>
              <XlsxEditor.Menu.Row
                label="Show the stored sheet"
                disabled={!view.canReset}
                disabledReason="The stored sheet is open, or a sheet is opening."
                onSelect={reset}
              />
              <XlsxEditor.Menu.Row
                label="Download the calculated copy"
                icon={<Icon name="file_download" />}
                disabled={!view.canDownload}
                disabledReason="The sheet is not a current result from the server."
                onSelect={download}
              />
            </XlsxEditor.Menu.File>
          </XlsxEditor.Menu>
          <div className="demo-topbar__actions">
            <span
              className="demo-pill"
              role="img"
              aria-label="View only"
              title="View only. The server makes each change."
            >
              <Icon name="visibility" />
              <span className="demo-pill__label">View only</span>
            </span>
            <ThemeToggle
              value={theme}
              onChange={(next) => {
                setTheme(next);
                rememberTheme(next);
              }}
            />
            <span className="demo-topbar__divider" />
            <button
              className="demo-btn demo-btn--primary demo-btn--sm"
              aria-label="Download"
              title="Download the calculated copy"
              {...command(view.canDownload, download)}
            >
              <Icon name="file_download" />
              <span className="demo-btn__label">Download</span>
            </button>
          </div>
        </header>
        <main className="demo-main">
          <h1 className="demo-sr-only">Items.xlsx, server calculation</h1>
          {hasToolbar ? (
            <div className="demo-dock">
              <XlsxEditor.Toolbar hidden={['file.save']} />
            </div>
          ) : null}
          <div className="demo-workspace">
            <section ref={strip} className="sample-strip" aria-label="Server calculation">
              <div className="sample-group" role="group" aria-labelledby="quantity">
                <span id="quantity" className="sample-label">
                  Quantity (B2)
                </span>
                <div className="sample-choices">
                  {QUANTITIES.map((quantity) => (
                    <button
                      key={quantity}
                      aria-label={`Calculate with quantity ${quantity}`}
                      aria-pressed={view.choice === quantity}
                      {...command(view.canChoose, () => calculation.current?.choose(quantity))}
                    >
                      {quantity}
                    </button>
                  ))}
                </div>
              </div>
              <button
                className="demo-btn demo-btn--quiet demo-btn--sm sample-reset"
                {...command(view.canReset, reset)}
              >
                Stored sheet
              </button>
              <div
                className="sample-state"
                role="status"
                aria-label="Calculation"
                data-state={view.state}
              >
                <strong>{view.b2 === null ? 'No sheet' : `B2 = ${view.b2}`}</strong>
                <span className="sample-tag">{view.tag}</span>
                <span className="sample-message">{view.message}</span>
              </div>
            </section>
            <Workbench />
          </div>
        </main>
      </XlsxEditor.Viewport>
    </XlsxEditor.Root>
  );
}
