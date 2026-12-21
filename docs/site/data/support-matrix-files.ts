/**
 * The rows of the support matrix for file handling: the inventory and refusal of file variants,
 * new workbooks, and the save session. `support-matrix.ts` lists them in its order; the rules of
 * that file hold here.
 */

import type { SupportFeature } from './support-matrix.ts';

const CORE = 'packages/core/src';

export const FILE_REFUSAL_FEATURES: readonly SupportFeature[] = [
  {
    id: 'refusals.unsupported-files',
    name: 'Files that do not open',
    category: 'refusals',
    status: 'supported',
    notes:
      'The file session inspects a file before an open and converts nothing. Each refused variant has its own code: an encrypted package, another compound file, bytes that are not a package, or a damaged package. A binary workbook, an add-in, and a Strict package are refused too. The open workbook and its edits stay.',
    docsLink: '/docs/file-handling',
    evidence: {
      tests: [
        `${CORE}/store/__tests__/file-inventory.test.ts`,
        `${CORE}/editor/__tests__/file-session.test.ts`,
      ],
    },
  },
];

export const FILE_SAVE_FEATURES: readonly SupportFeature[] = [
  {
    id: 'save.new-workbooks',
    name: 'Blank workbooks and workbooks from templates',
    category: 'save',
    status: 'partial',
    notes:
      'The file session opens a blank workbook with one sheet, or a separate workbook from a template with only the given input ranges cleared. Formulas, names, number formats, protection, and unknown parts stay, and the template bytes never change. The save check covers a blank workbook and two workbooks from a protected template, with and without a cleared input range. Each one is saved, and edited with a number in an unlocked cell. No edit of its own covers the file session yet.',
    docsLink: '/docs/file-handling',
    evidence: {
      saveVerified: ['file-blank', 'file-template', 'file-template-kept'],
      tests: [
        `${CORE}/store/__tests__/new-workbook.test.ts`,
        `${CORE}/editor/__tests__/file-session.test.ts`,
        'scripts/fixtures/file-catalog.test.ts',
      ],
    },
  },
  {
    id: 'save.conflicts-recovery',
    name: 'Save conflicts, recovery copies, and autosave',
    category: 'save',
    status: 'partial',
    notes:
      'A save to a host destination checks its version first. A conflict or a failed write keeps the old bytes and every edit, and writes a recovery copy when the host keeps them. An overwrite replaces only the version that a conflict reported. Recovery copies have a bounded count and size, and open only by an explicit call. A session removes only the copies that it wrote. Autosave is off until the host turns it on. A save writes only the document that it opened, to the destination that the session copied at the call, and never commits an open cell edit. No save check covers the saved copies yet.',
    docsLink: '/docs/file-handling',
    evidence: {
      tests: [
        `${CORE}/store/__tests__/save-session.test.ts`,
        `${CORE}/editor/__tests__/file-session.test.ts`,
      ],
    },
  },
];
