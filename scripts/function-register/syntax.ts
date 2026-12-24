// The input reader, the writer and the paste translator share the static
// spelling rules in core. Check them against the inventory here so the
// browser does not need the register or any executable handler.
import { extensionExamples } from './extension-examples';
import { moveCopiedFormula, readFormulaInput } from '../../packages/core/src/store/formula/format';
import {
  INVESTIGATIONS,
  STORED_HELPERS,
  PRESERVED_PREFIXES,
  type Register,
} from '../../packages/server/src/function-register';

// Checked extension arguments for entry and translation. A recognized
// prefix alone cannot give another function the same input contract.
const textInput = new Map<string, string>([
  ...extensionExamples,
  ['GROUPBY', '(a1,2,SUM,0,0)'],
  ['PIVOTBY', '(a1,1,2,COUNT,0,0,,0)'],
  ['FORMATNUMBER', '(a1,"0.00")'],
  ['ENTITY', '("v","n",a1)'],
  ['FIELDVALUE', '(a1,"n")'],
  ['VALUETOTEXT', '(a1)'],
  ['DBCS', '(a1)'],
  ['FORECAST.ETS', '(a1,2,1,,1)'],
  ['FORECAST.ETS.CONFINT', '(a1,2,1,0.9)'],
  ['FORECAST.ETS.SEASONALITY', '(a1,1)'],
  ['FORECAST.ETS.STAT', '(a1,1,8)'],
  ['EUROCONVERT', '(a1,"EUR","DEM")'],
  ['ENCODEURL', '(a1)'],
  ['FILTERXML', '(a1,"/r")'],
  ['TEXTJOIN', '("/",TRUE,a1)'],
  ['REGEXTEST', '(a1,"^abc")'],
  ['REGEXEXTRACT', '(a1,"[0-9]+",1)'],
  ['REGEXREPLACE', '(a1,"abc","def",,1)'],
]);

/**
 * Check the spelling of a call (ECMA-376 Part 1, 18.17.2.4) in x:f
 * (CT_CellFormula, 18.3.1.40). The A1 argument tests translation only.
 * A syntactically valid call need not accept that argument at run time.
 */
export function syntaxProblems(
  register: Register,
  read = readFormulaInput,
  move = moveCopiedFormula
): string[] {
  const problems: string[] = [];
  function refused(name: string) {
    const input = read(name + '(A1)');
    const problem = name.startsWith('.') ? 'unexpected-character' : 'unsupported-function';
    if (input.ok || input.problem !== problem)
      problems.push(`${name}: expected ${problem} on entry`);
  }

  for (const row of register.list) {
    const { name, key } = row;
    const standard = row.definition !== 'extension';
    const example = textInput.get(key);
    if (example !== undefined) {
      const worksheet = key === 'FILTER' || key === 'SORT';
      const prefix = worksheet ? '_xlfn._xlws.' : '_xlfn.';
      const stored = key === 'DBCS' || key === 'EUROCONVERT' ? key : prefix + key;
      if (worksheet) refused('_xlfn.' + name);
      for (const spelling of [name, name.toLowerCase(), prefix + name]) {
        const input = read(spelling + example);
        if (!input.ok || input.text !== stored + example.replace('a1', 'A1')) {
          problems.push(`${spelling}: wrong entry spelling`);
          continue;
        }
        const translated = move(input.text, { rows: 1, cols: 1 });
        const pasted = translated.ok ? read(translated.text) : translated;
        if (!pasted.ok || pasted.text !== stored + example.replace('a1', 'B2'))
          problems.push(`${spelling}: wrong copied spelling`);
      }
      if (key === 'RANDARRAY' || key === 'SHEET' || key === 'SHEETS') {
        const zero = read(name + '()');
        if (!zero.ok || zero.text !== stored + '()') problems.push(name + ': empty list refused');
        if (read(name + '(1,1,1,1,1,1)').ok) problems.push(name + ': too many arguments accepted');
      } else {
        const missing = read(name + '()');
        if (missing.ok || missing.problem !== 'unsupported-function')
          problems.push(`${name}: missing arguments accepted`);
      }
    } else if (!standard) {
      refused(name);
      refused(name.toLowerCase());
      if (row.status === 'verified') problems.push(`${name}: verified without input syntax`);
    } else {
      for (const spelling of [name, name.toLowerCase()]) {
        const input = read(spelling + '(a1)');
        if (!input.ok || input.text !== key + '(A1)') {
          problems.push(`${spelling}: wrong entry spelling`);
          continue;
        }
        const translated = move(input.text, { rows: 1, cols: 1 });
        const pasted = translated.ok ? read(translated.text) : translated;
        if (!pasted.ok || pasted.text !== key + '(B2)')
          problems.push(`${spelling}: wrong copied spelling`);
      }
    }
    // A saved prefix or a reviewed implementation cannot enable new input.
    for (const prefix of PRESERVED_PREFIXES) {
      if (example !== undefined && prefix === '_xlfn.') refused(prefix + prefix + name);
      else refused(prefix + name);
    }
    for (const { id, review } of row.signatures) {
      if (!review) continue;
      // A spelling for a saved extension must still identify this row. In
      // particular, a prefix cannot transfer a signature to a different call.
      if (
        standard
          ? review.spelling !== key
          : ![name, '_xlfn.' + name, '_xlfn._xlws.' + name].includes(review.spelling)
      )
        problems.push(`${name}/${id}: saved spelling differs from input`);
      for (const alias of review.aliases) {
        const result = read(alias + '(A1)');
        if (!result.ok || result.text !== review.spelling + '(A1)')
          problems.push(`${name}/${id}: unverified alias ${alias}`);
      }
    }
  }
  for (const { name } of [...INVESTIGATIONS, ...STORED_HELPERS]) {
    refused(name);
    refused(name.toLowerCase());
  }
  return problems;
}
