// A name can refer to a constant or formula as well as cells (ECMA-376 Part 1, 18.17.2.5).
// The list may omit it. Accepting the edit must still store the name that the user typed.
import { afterEach, describe, expect, test } from 'bun:test';
import {
  chosen,
  content,
  destroyEditors,
  key,
  open,
  options,
  revision,
} from './formula-draft-mount.ts';

afterEach(destroyEditors);

const names = [
  '<definedName name="Levy">94.15</definedName>',
  '<definedName name="Levy_2025">Costs!$C$2</definedName>',
  '<definedName name="Fees">OFFSET(Costs!$C$1,0,0,3,1)</definedName>',
  '<definedName name="Fees_old">Costs!$B$1:$B$3</definedName>',
  '<definedName name="Tax" hidden="1">Costs!$C$1</definedName>',
  '<definedName name="Tax_old">Costs!$C$2</definedName>',
  '<definedName name="Rate">0.2</definedName>',
  '<definedName name="Costs">12</definedName>',
  '<definedName name="Local">Costs!$C$1</definedName>',
  '<definedName name="Local" localSheetId="0">2</definedName>',
  '<definedName name="LocalRate">Costs!$C$3</definedName>',
].join('');

for (const where of ['cell', 'bar'] as const) {
  describe(`complete names in the ${where}`, () => {
    for (const word of ['Levy', 'feES', 'Tax', 'Rate', 'Costs', 'Local']) {
      for (const accept of ['Enter', 'Tab']) {
        test(`${accept} keeps ${word} when the list omits it`, async () => {
          const text = `=B2*${word}`;
          const m = await open(where, text, { definedNames: names });
          const before = revision(m);
          expect(options(m)).toHaveLength(0);
          const event = key(m.field, accept);
          if (where === 'bar') {
            expect(event.defaultPrevented).toBe(false);
            expect(m.editor.commitEdit(accept === 'Tab' ? 'right' : 'down').ok).toBe(true);
          }
          expect(revision(m)).not.toBe(before);
          expect(content(m, 'D1')).toBe(text);
        });
      }
    }

    test('a name on another sheet does not hide a choice here', async () => {
      const m = await open(where, '=Levy', {
        definedNames:
          '<definedName name="Levy" localSheetId="1">2</definedName>' +
          '<definedName name="Levy_2025">Costs!$C$2</definedName>',
      });
      expect(chosen(m)).toBe('Levy_2025');
    });
  });
}
