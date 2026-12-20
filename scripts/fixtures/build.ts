// Build the synthetic fixtures under `fixtures/`.
//
//   bun run fixtures:build            write every fixture
//   bun run fixtures:build --check    fail when a committed fixture differs from its build
//
// Each fixture also needs a reference PDF next to it (`AGENTS.md`, "Fidelity"). The calculation
// fixture (`calc-catalog.ts`, in `fixtures/calc/`), the generated new workbooks
// (`file-catalog.ts`, in `fixtures/files/`), the pivot table reports (`pivot-catalog.ts`, in
// `fixtures/pivot/`), the drawings (`drawing-catalog.ts`, in `fixtures/drawing/`) and the item
// workbooks (`items-catalog.ts`, in `fixtures/items/`) have no rendered pages.

import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { dirname } from 'node:path';
import { SAVE_FIXTURES, fixtureBytes, fixtureSource, isGeneratedFixture } from './save-catalog.ts';

const OUT = 'fixtures';
if (
  new Date(0).getTimezoneOffset() !== 0 ||
  new Date(Date.UTC(1980, 0, 2, 12)).getTimezoneOffset() !== 0
)
  throw new Error('Build fixtures in UTC (TZ=UTC): the zip entry time reads local fields.');
const check = process.argv.includes('--check');
const stale: string[] = [];
for (const fixture of SAVE_FIXTURES) {
  // The extension must agree with the content type of the main part. A desktop application
  // expects the extension `.xlsm` for the macro-enabled content type. A generated fixture is a
  // workbook with the extension xlsx.
  if (
    !isGeneratedFixture(fixture) &&
    (fixture.workbook().macroEnabled === true) !== (fixture.extension === 'xlsm')
  )
    throw new Error(
      `${fixture.name}: a macro-enabled workbook needs the extension xlsm, and only it may have it.`
    );
  const bytes = fixtureBytes(fixture);
  const path = fixtureSource(fixture.name);
  if (check) {
    if (!existsSync(path) || Buffer.compare(readFileSync(path), Buffer.from(bytes)) !== 0)
      stale.push(path);
  } else {
    mkdirSync(dirname(path), { recursive: true });
    writeFileSync(path, bytes);
  }
}
if (stale.length) {
  console.error(
    `Fixtures differ from their build:\n  ${stale.join('\n  ')}\nFix: bun run fixtures:build`
  );
  process.exit(1);
}
console.log(`${check ? 'Checked' : 'Built'} ${SAVE_FIXTURES.length} fixtures in ${OUT}/.`);
