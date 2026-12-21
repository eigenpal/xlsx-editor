import { expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { Window } from 'happy-dom';
import { retained } from './page/retained';

test('a refused formula and an open draft keep their line breaks and labels', () => {
  const win = new Window();
  const page = readFileSync(new URL('./page/index.html', import.meta.url), 'utf8');
  const doc = new win.DOMParser().parseFromString(page, 'text/html') as unknown as Document;
  const show = retained(() => false, doc);
  const formula = 'B2*\nC2';
  const draft = 'first line\nsecond line';
  show(
    {
      pending: [],
      unconfirmed: [
        {
          inputId: 1,
          reason: 'refused',
          command: {
            kind: 'edit',
            selectionBefore: null,
            selectionAfter: null,
            ops: [
              {
                op: 'setCellValue',
                sheet: 'Items',
                ref: 'D2',
                value: { type: 'formula', text: formula },
              },
            ],
          },
        },
      ],
    },
    true,
    draft
  );
  const field = doc.querySelector<HTMLTextAreaElement>('textarea#kept-value')!;
  const label = doc.querySelector('label[for="kept-value"]')!;
  expect(field.readOnly).toBe(true);
  expect(field.hidden).toBe(false);
  expect(label.textContent).toBe('Items!D2');
  expect(field.value).toBe('=' + formula);
  doc.querySelector<HTMLButtonElement>('#next')!.click();
  expect(label.textContent).toBe('Open draft');
  expect(field.value).toBe(draft);
  doc.querySelector<HTMLButtonElement>('#previous')!.click();
  expect(field.value).toBe('=' + formula);
  show(null);
  expect(field.value).toBe('');
  expect(doc.querySelector<HTMLElement>('#kept')!.hidden).toBe(true);
});
