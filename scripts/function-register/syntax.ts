// The input reader, the writer and the paste translator share the static
// spelling rules in core. Check them against the inventory here so the
// browser does not need the register or any executable handler.
import { moveCopiedFormula, readFormulaInput } from '../../packages/core/src/store/formula/format';
import {
  INVESTIGATIONS,
  STORED_HELPERS,
  PRESERVED_PREFIXES,
  type Register,
} from '../../packages/server/src/function-register';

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
    if (!standard) {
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
    for (const prefix of PRESERVED_PREFIXES) refused(prefix + name);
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
