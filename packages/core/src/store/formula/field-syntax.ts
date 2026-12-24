// Field calls use postfix notation. Their receiver must remain a token in
// its own right so a copy moves the reference (ECMA-376 Part 1, 18.17.2.3).
// Only the suffixes in field-input.test.ts use this extension to 18.17.2.4.
// A dot in any other name, prefix or numerical constant keeps its meaning.
export const fieldCalls: ReadonlyMap<string, readonly [number, number]> = new Map([
  ['.GETFIELDNAMES', [0, 0]],
  ['.GETFIELDVALUES', [0, 254]],
  ['.GETFIELDS', [0, 254]],
  ['.HASFIELD', [1, 1]],
  ['.REMOVEFIELDS', [1, 254]],
  ['.SETENTITYTEXT', [1, 1]],
  ['.SETFIELDS', [2, 252]],
  ['.SETICON', [0, 1]],
  ['.SETNUMBERFORMAT', [0, 1]],
]);
export function fieldSuffix(word: string) {
  const i = word.lastIndexOf('.');
  if (i < 0) return -1;
  const name = word.slice(i);
  return /^\.[A-Za-z]+$/.test(name) && fieldCalls.has(name.toUpperCase()) ? i : -1;
}
