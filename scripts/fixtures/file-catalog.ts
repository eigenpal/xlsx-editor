// The new workbooks of the file session as save fixtures: a blank workbook, and two workbooks from
// a protected template, one with its input range cleared and one with no range cleared. The
// public functions `blankWorkbook` and `workbookFromTemplate` generate their bytes, from the
// synthetic template of the file safety tests (`protectedTemplate`), so the fixtures are what a
// host gets. They are not rendered, so they have no reference PDF, and they live in
// `fixtures/files/`, outside `FIXTURES`, as the calculation fixture lives in `fixtures/calc/`.
//
// The engine's zip writer gives the same bytes on each run in UTC, whatever the bytes of the
// template archive are. `scripts/fixtures/build.ts` writes and checks the files.

import { join } from 'node:path';
import {
  blankWorkbook,
  workbookFromTemplate,
  type NewWorkbookResult,
} from '../../packages/core/src/store/index.ts';
import { protectedTemplate } from '../../packages/core/src/store/__tests__/file-variants.ts';
import type { GeneratedFixture } from './save-catalog.ts';

/** The folder of the generated fixtures, relative to the repository root. */
export const FILE_FIXTURE_DIR = join('fixtures', 'files');

/** The bytes of a new workbook, or a thrown error that names the refusal. */
function made(name: string, result: NewWorkbookResult): Uint8Array {
  if (!result.ok) throw new Error(`${name}: the new workbook is refused (${result.code})`);
  return result.bytes;
}

/** The input range of the protected template: the unlocked cells `B2:B3` of the sheet `Form`. */
const RESET = [{ sheet: 'Form', ref: 'B2:B3' }] as const;

export const FILE_FIXTURES: readonly GeneratedFixture[] = [
  {
    name: 'file-blank',
    purpose: 'A blank workbook of the file session keeps its one sheet through a numeric edit.',
    generate: () => made('file-blank', blankWorkbook('New sheet')),
    edits: [{ sheet: 'New sheet', ref: 'B2', value: 42 }],
  },
  {
    name: 'file-template',
    purpose:
      'A workbook from a protected template, with its input range cleared, keeps the protection, the name, the formats, the formula, and the unknown part through a numeric edit of an unlocked input cell.',
    generate: () => made('file-template', workbookFromTemplate(protectedTemplate(), RESET)),
    edits: [{ sheet: 'Form', ref: 'B2', value: 42 }],
    protectedSheets: ['Form'],
  },
  {
    name: 'file-template-kept',
    purpose:
      'A workbook from a protected template with no range cleared keeps the input values and the template content through a numeric edit of an unlocked input cell.',
    generate: () => made('file-template-kept', workbookFromTemplate(protectedTemplate())),
    edits: [{ sheet: 'Form', ref: 'B2', value: 42 }],
    protectedSheets: ['Form'],
  },
];
