// The grid and record checks read the same x:v (ST_Xstring, ECMA-376 Part 1, 18.3.1.96).
// The type of x:c (CT_Cell, 18.3.1.4) selects a number or a shared string index
// (ST_CellType, 18.18.11). An invalid value gives no key for a conditional sum.

const isDigit = (c: number): boolean => c >= 48 && c <= 57;

/**
 * A finite `xsd:double` (XML Schema), as in `x:c/x:v` of a number cell (`CT_Cell`; the schema
 * types `x:v` as `ST_Xstring`): an optional sign, digits with an optional point, and an optional
 * exponent. Refuses hex, binary, and octal literals, surrounding spaces,
 * `INF`, and `NaN`. One pass, no regular expression.
 */
export function parseDouble(raw: string): number | undefined {
  const n = raw.length;
  if (n === 0 || n > 64) return undefined;
  let i = 0;
  if (raw[i] === '+' || raw[i] === '-') i++;
  let digits = 0;
  while (i < n && isDigit(raw.charCodeAt(i))) {
    i++;
    digits++;
  }
  if (raw[i] === '.') {
    i++;
    while (i < n && isDigit(raw.charCodeAt(i))) {
      i++;
      digits++;
    }
  }
  if (digits === 0) return undefined;
  if (raw[i] === 'e' || raw[i] === 'E') {
    i++;
    if (raw[i] === '+' || raw[i] === '-') i++;
    let expDigits = 0;
    while (i < n && isDigit(raw.charCodeAt(i))) {
      i++;
      expDigits++;
    }
    if (expDigits === 0) return undefined;
  }
  if (i !== n) return undefined;
  const value = Number(raw);
  return Number.isFinite(value) ? value : undefined;
}

/** A shared string index: decimal digits only, at most 9, no sign and no spaces. */
export function decimalIndex(raw: string): number | undefined {
  if (raw.length === 0 || raw.length > 9) return undefined;
  let value = 0;
  for (let k = 0; k < raw.length; k++) {
    const c = raw.charCodeAt(k);
    if (!isDigit(c)) return undefined;
    value = value * 10 + (c - 48);
  }
  return value;
}
