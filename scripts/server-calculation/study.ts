// Supervisor entry of the workbook open and read study (server-workbook-calculation task 2.2).
// Development-only. The host launcher (`scripts/server-isolation/study.ts --kind workbook`)
// bundles it as study.mjs and starts it inside the verified run scope. It runs the production
// exercise of each case (`exercise.ts`) through `runWorkbookStudy`. Importing the module runs no
// job.
import { realpathSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { exercise } from './exercise';
import { runWorkbookStudy } from './study-run';

if (process.argv[1] && realpathSync(process.argv[1]) === fileURLToPath(import.meta.url)) {
  try {
    process.exitCode =
      process.argv.length === 3 && (await runWorkbookStudy(process.argv[2]!, exercise)) ? 0 : 1;
  } catch {
    process.exitCode = 1;
  }
}
