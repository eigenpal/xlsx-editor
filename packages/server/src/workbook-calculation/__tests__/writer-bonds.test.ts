/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
import { test } from 'bun:test';
import { check } from './numerical-inputs';

// ECMA-376 Part 1, 18.17.7.2.
test('ACCRINT accrues six months of an annual coupon', () => {
  check('ACCRINT(Inputs!L1,Inputs!L3,Inputs!L2,0.12,Inputs!N5,1,0)', 60, 1e-12, {
    ref: 'N5',
    value: 500,
    after: 30,
  });
});
test('ACCRINT uses the default day count without a basis', () => {
  check('ACCRINT(Inputs!L1,Inputs!L3,Inputs!L2,0.12,Inputs!N5,1)', 60, 1e-12);
});
test('ACCRINT uses the default day count with an empty basis', () => {
  check('ACCRINT(Inputs!L1,Inputs!L3,Inputs!L2,0.12,Inputs!N5,1,)', 60, 1e-12);
});
test('ACCRINT reads the same dates in the 1904 system', () => {
  check('ACCRINT(Inputs!L1,Inputs!L3,Inputs!L2,0.12,Inputs!N5,1,0)', 60, 1e-12, undefined, true);
});
test('ACCRINT truncates the supplied fractional basis', () => {
  check('ACCRINT(Inputs!L1,Inputs!L3,Inputs!L2,0.12,Inputs!N5,1,0.9)', 60, 1e-12);
});

// ECMA-376 Part 1, 18.17.7.3.
test('ACCRINTM accrues half the annual interest at maturity', () => {
  check('ACCRINTM(Inputs!L1,Inputs!L2,0.125,Inputs!N5,0)', 62.5, 1e-12, {
    ref: 'N5',
    value: 500,
    after: 31.25,
  });
});
test('ACCRINTM uses the default day count without a basis', () => {
  check('ACCRINTM(Inputs!L1,Inputs!L2,0.125,Inputs!N5)', 62.5, 1e-12);
});
test('ACCRINTM uses the default day count with an empty basis', () => {
  check('ACCRINTM(Inputs!L1,Inputs!L2,0.125,Inputs!N5,)', 62.5, 1e-12);
});
test('ACCRINTM reads the same dates in the 1904 system', () => {
  check('ACCRINTM(Inputs!L1,Inputs!L2,0.125,Inputs!N5,0)', 62.5, 1e-12, undefined, true);
});
test('ACCRINTM truncates the supplied fractional basis', () => {
  check('ACCRINTM(Inputs!L1,Inputs!L2,0.125,Inputs!N5,0.9)', 62.5, 1e-12);
});

// ECMA-376 Part 1, 18.17.7.57.
test('COUPDAYBS counts days from January to settlement', () => {
  check('COUPDAYBS(Inputs!L1+90,Inputs!L5,Inputs!A2,0)', 90, 0, {
    ref: 'L1',
    value: 36924,
    after: 120,
  });
});
test('COUPDAYBS uses the default day count without a basis', () => {
  check('COUPDAYBS(Inputs!L1+90,Inputs!L5,Inputs!A2)', 90);
});
test('COUPDAYBS uses the default day count with an empty basis', () => {
  check('COUPDAYBS(Inputs!L1+90,Inputs!L5,Inputs!A2,)', 90);
});
test('COUPDAYBS reads the same dates in the 1904 system', () => {
  check('COUPDAYBS(Inputs!L1+90,Inputs!L5,Inputs!A2,0)', 90, 0, undefined, true);
});
test('COUPDAYBS truncates the supplied fractional basis', () => {
  check('COUPDAYBS(Inputs!L1+90,Inputs!L5,Inputs!A2,0.9)', 90);
});

// ECMA-376 Part 1, 18.17.7.58.
test('COUPDAYS counts six months per coupon', () => {
  check('COUPDAYS(Inputs!L1+90,Inputs!L5,Inputs!A2,0)', 180, 0, {
    ref: 'A2',
    value: 1,
    after: 360,
  });
});
test('COUPDAYS uses the default day count without a basis', () => {
  check('COUPDAYS(Inputs!L1+90,Inputs!L5,Inputs!A2)', 180);
});
test('COUPDAYS uses the default day count with an empty basis', () => {
  check('COUPDAYS(Inputs!L1+90,Inputs!L5,Inputs!A2,)', 180);
});
test('COUPDAYS reads the same dates in the 1904 system', () => {
  check('COUPDAYS(Inputs!L1+90,Inputs!L5,Inputs!A2,0)', 180, 0, undefined, true);
});
test('COUPDAYS truncates the supplied fractional basis', () => {
  check('COUPDAYS(Inputs!L1+90,Inputs!L5,Inputs!A2,0.9)', 180);
});

// ECMA-376 Part 1, 18.17.7.59.
test('COUPDAYSNC counts days between settlement and July', () => {
  check('COUPDAYSNC(Inputs!L1+90,Inputs!L5,Inputs!A2,0)', 90, 0, {
    ref: 'A2',
    value: 1,
    after: 270,
  });
});
test('COUPDAYSNC uses the default day count without a basis', () => {
  check('COUPDAYSNC(Inputs!L1+90,Inputs!L5,Inputs!A2)', 90);
});
test('COUPDAYSNC uses the default day count with an empty basis', () => {
  check('COUPDAYSNC(Inputs!L1+90,Inputs!L5,Inputs!A2,)', 90);
});
test('COUPDAYSNC reads the same dates in the 1904 system', () => {
  check('COUPDAYSNC(Inputs!L1+90,Inputs!L5,Inputs!A2,0)', 90, 0, undefined, true);
});
test('COUPDAYSNC truncates the supplied fractional basis', () => {
  check('COUPDAYSNC(Inputs!L1+90,Inputs!L5,Inputs!A2,0.9)', 90);
});

// ECMA-376 Part 1, 18.17.7.60.
test('COUPNCD returns the July coupon serial', () => {
  check('COUPNCD(Inputs!L1+90,Inputs!L5,Inputs!A2,0)', 37075, 0, {
    ref: 'A2',
    value: 1,
    after: 37259,
  });
});
test('COUPNCD uses the default day count without a basis', () => {
  check('COUPNCD(Inputs!L1+90,Inputs!L5,Inputs!A2)', 37075);
});
test('COUPNCD uses the default day count with an empty basis', () => {
  check('COUPNCD(Inputs!L1+90,Inputs!L5,Inputs!A2,)', 37075);
});
test('COUPNCD reads the same dates in the 1904 system', () => {
  check('COUPNCD(Inputs!L1+90,Inputs!L5,Inputs!A2,0)', 35613, 0, undefined, true);
});
test('COUPNCD truncates the supplied fractional basis', () => {
  check('COUPNCD(Inputs!L1+90,Inputs!L5,Inputs!A2,0.9)', 37075);
});

// ECMA-376 Part 1, 18.17.7.61.
test('COUPNUM counts the four coupons after settlement', () => {
  check('COUPNUM(Inputs!L1+90,Inputs!L5,Inputs!A2,0)', 4, 0, { ref: 'A2', value: 1, after: 2 });
});
test('COUPNUM uses the default day count without a basis', () => {
  check('COUPNUM(Inputs!L1+90,Inputs!L5,Inputs!A2)', 4);
});
test('COUPNUM uses the default day count with an empty basis', () => {
  check('COUPNUM(Inputs!L1+90,Inputs!L5,Inputs!A2,)', 4);
});
test('COUPNUM reads the same dates in the 1904 system', () => {
  check('COUPNUM(Inputs!L1+90,Inputs!L5,Inputs!A2,0)', 4, 0, undefined, true);
});
test('COUPNUM truncates the supplied fractional basis', () => {
  check('COUPNUM(Inputs!L1+90,Inputs!L5,Inputs!A2,0.9)', 4);
});

// ECMA-376 Part 1, 18.17.7.62.
test('COUPPCD returns the previous January serial', () => {
  check('COUPPCD(Inputs!L1+90,Inputs!L5,Inputs!A2,0)', 36894, 0, {
    ref: 'L1',
    value: 37075,
    after: 37075,
  });
});
test('COUPPCD uses the default day count without a basis', () => {
  check('COUPPCD(Inputs!L1+90,Inputs!L5,Inputs!A2)', 36894);
});
test('COUPPCD uses the default day count with an empty basis', () => {
  check('COUPPCD(Inputs!L1+90,Inputs!L5,Inputs!A2,)', 36894);
});
test('COUPPCD reads the same dates in the 1904 system', () => {
  check('COUPPCD(Inputs!L1+90,Inputs!L5,Inputs!A2,0)', 35432, 0, undefined, true);
});
test('COUPPCD truncates the supplied fractional basis', () => {
  check('COUPPCD(Inputs!L1+90,Inputs!L5,Inputs!A2,0.9)', 36894);
});

// ECMA-376 Part 1, 18.17.7.91.
test('DISC saves the discount on a one year security', () => {
  check('DISC(Inputs!L1,Inputs!L3,75,Inputs!N1,0)', 0.25, 1e-15, {
    ref: 'N1',
    value: 150,
    after: 0.5,
  });
});
test('The DISC uses the default day count without a basis', () => {
  check('DISC(Inputs!L1,Inputs!L3,75,Inputs!N1)', 0.25, 1e-15);
});
test('The DISC uses the default day count with an empty basis', () => {
  check('DISC(Inputs!L1,Inputs!L3,75,Inputs!N1,)', 0.25, 1e-15);
});
test('The DISC takes the first basis in a constant array', () => {
  check('DISC(Inputs!L1,Inputs!L3,75,Inputs!N1,{0,5})', 0.25, 1e-15);
});
test('The DISC truncates the supplied fractional basis', () => {
  check('DISC(Inputs!L1,Inputs!L3,75,Inputs!N1,0.9)', 0.25, 1e-15);
});

// ECMA-376 Part 1, 18.17.7.101.
// Payments of 25 and 125 discount to 20 and 80.
test('DURATION weights two discounted annual payments by time', () => {
  check('DURATION(Inputs!L1,Inputs!L5,0.25,Inputs!M2,1,0)', 1.8, 1e-14, {
    ref: 'M2',
    value: 0,
    after: 275 / 150,
  });
});
test('The DURATION uses the default day count without a basis', () => {
  check('DURATION(Inputs!L1,Inputs!L5,0.25,Inputs!M2,1)', 1.8, 1e-14);
});
test('The DURATION uses the default day count with an empty basis', () => {
  check('DURATION(Inputs!L1,Inputs!L5,0.25,Inputs!M2,1,)', 1.8, 1e-14);
});
test('The DURATION reads the same dates in the 1904 system', () => {
  check('DURATION(Inputs!L1,Inputs!L5,0.25,Inputs!M2,1,0)', 1.8, 1e-14, undefined, true);
});
test('The DURATION truncates the supplied fractional basis', () => {
  check('DURATION(Inputs!L1,Inputs!L5,0.25,Inputs!M2,1,0.9)', 1.8, 1e-14);
});

// ECMA-376 Part 1, 18.17.7.171.
test('INTRATE reads the redemption of an annual security', () => {
  check('INTRATE(Inputs!L1,Inputs!L3,80,Inputs!N1,0)', 0.25, 1e-15, {
    ref: 'N1',
    value: 120,
    after: 0.5,
  });
});
test('INTRATE uses the default day count without a basis', () => {
  check('INTRATE(Inputs!L1,Inputs!L3,80,Inputs!N1)', 0.25, 1e-15);
});
test('INTRATE uses the default day count with an empty basis', () => {
  check('INTRATE(Inputs!L1,Inputs!L3,80,Inputs!N1,)', 0.25, 1e-15);
});
test('INTRATE takes the first basis in a constant array', () => {
  check('INTRATE(Inputs!L1,Inputs!L3,80,Inputs!N1,{0,5})', 0.25, 1e-15);
});
test('INTRATE truncates the supplied fractional basis', () => {
  check('INTRATE(Inputs!L1,Inputs!L3,80,Inputs!N1,0.9)', 0.25, 1e-15);
});

// ECMA-376 Part 1, 18.17.7.208.
test('MDURATION discounts the weighted payment time', () => {
  check('MDURATION(Inputs!L1,Inputs!L5,0.25,Inputs!M2,1,0)', 1.44, 1e-14, {
    ref: 'M2',
    value: 0,
    after: 275 / 150,
  });
});
test('MDURATION uses the default day count without a basis', () => {
  check('MDURATION(Inputs!L1,Inputs!L5,0.25,Inputs!M2,1)', 1.44, 1e-14);
});
test('MDURATION uses the default day count with an empty basis', () => {
  check('MDURATION(Inputs!L1,Inputs!L5,0.25,Inputs!M2,1,)', 1.44, 1e-14);
});
test('MDURATION reads the same dates in the 1904 system', () => {
  check('MDURATION(Inputs!L1,Inputs!L5,0.25,Inputs!M2,1,0)', 1.44, 1e-14, undefined, true);
});
test('MDURATION truncates the supplied fractional basis', () => {
  check('MDURATION(Inputs!L1,Inputs!L5,0.25,Inputs!M2,1,0.9)', 1.44, 1e-14);
});

// ECMA-376 Part 1, 18.17.7.241.
// The short coupon is 9. Discount payments by 1.1 and 1.1³. Accrued interest is 3.
test('ODDFPRICE prices a short first coupon with a positive yield', () => {
  check(
    'ODDFPRICE(Inputs!L2,Inputs!L5,Inputs!L1+90,Inputs!L3,0.12,0.21,Inputs!N1,1,0)',
    9 / 1.1 + 112 / 1.331 - 3,
    1e-12,
    { ref: 'N1', value: 200, after: 9 / 1.1 + 212 / 1.331 - 3 }
  );
});
test('ODDFPRICE uses the default day count without a basis', () => {
  check(
    'ODDFPRICE(Inputs!L2,Inputs!L5,Inputs!L1+90,Inputs!L3,0.12,0.21,Inputs!N1,1)',
    9 / 1.1 + 112 / 1.331 - 3,
    1e-12
  );
});
test('ODDFPRICE uses the default day count with an empty basis', () => {
  check(
    'ODDFPRICE(Inputs!L2,Inputs!L5,Inputs!L1+90,Inputs!L3,0.12,0.21,Inputs!N1,1,)',
    9 / 1.1 + 112 / 1.331 - 3,
    1e-12
  );
});
test('ODDFPRICE reads the same dates in the 1904 system', () => {
  check(
    'ODDFPRICE(Inputs!L2,Inputs!L5,Inputs!L1+90,Inputs!L3,0.12,0.21,Inputs!N1,1,0)',
    9 / 1.1 + 112 / 1.331 - 3,
    1e-12,
    undefined,
    true
  );
});
test('ODDFPRICE truncates the supplied fractional basis', () => {
  check(
    'ODDFPRICE(Inputs!L2,Inputs!L5,Inputs!L1+90,Inputs!L3,0.12,0.21,Inputs!N1,1,0.9)',
    9 / 1.1 + 112 / 1.331 - 3,
    1e-12
  );
});

// ECMA-376 Part 1, 18.17.7.242.
test('ODDFYIELD recovers yield from two discounted payments', () => {
  check(
    'ODDFYIELD(Inputs!L2,Inputs!L5,Inputs!L1+90,Inputs!L3,0.12,9/1.1+112/1.331-3,100,1,0)',
    0.21,
    2e-13
  );
});
test('ODDFYIELD uses the default day count without a basis', () => {
  check(
    'ODDFYIELD(Inputs!L2,Inputs!L5,Inputs!L1+90,Inputs!L3,0.12,9/1.1+112/1.331-3,100,1)',
    0.21,
    2e-13
  );
});
test('ODDFYIELD uses the default day count with an empty basis', () => {
  check(
    'ODDFYIELD(Inputs!L2,Inputs!L5,Inputs!L1+90,Inputs!L3,0.12,9/1.1+112/1.331-3,100,1,)',
    0.21,
    2e-13
  );
});
test('ODDFYIELD reads the same dates in the 1904 system', () => {
  check(
    'ODDFYIELD(Inputs!L2,Inputs!L5,Inputs!L1+90,Inputs!L3,0.12,9/1.1+112/1.331-3,100,1,0)',
    0.21,
    2e-13,
    undefined,
    true
  );
});
test('ODDFYIELD truncates the supplied fractional basis', () => {
  check(
    'ODDFYIELD(Inputs!L2,Inputs!L5,Inputs!L1+90,Inputs!L3,0.12,9/1.1+112/1.331-3,100,1,0.9)',
    0.21,
    2e-13
  );
});

// ECMA-376 Part 1, 18.17.7.243.
// The half-year coupon is 6. Discount 106 by 1.06, then subtract 3 accrued interest.
test('ODDLPRICE prices a short last coupon after three months', () => {
  check('ODDLPRICE(Inputs!L1+90,Inputs!L2,Inputs!L1,0.12,0.24,Inputs!N1,1,0)', 97, 1e-12, {
    ref: 'N1',
    value: 206,
    after: 197,
  });
});
test('ODDLPRICE uses the default day count without a basis', () => {
  check('ODDLPRICE(Inputs!L1+90,Inputs!L2,Inputs!L1,0.12,0.24,Inputs!N1,1)', 97, 1e-12);
});
test('ODDLPRICE uses the default day count with an empty basis', () => {
  check('ODDLPRICE(Inputs!L1+90,Inputs!L2,Inputs!L1,0.12,0.24,Inputs!N1,1,)', 97, 1e-12);
});
test('ODDLPRICE reads the same dates in the 1904 system', () => {
  check(
    'ODDLPRICE(Inputs!L1+90,Inputs!L2,Inputs!L1,0.12,0.24,Inputs!N1,1,0)',
    97,
    1e-12,
    undefined,
    true
  );
});
test('ODDLPRICE truncates the supplied fractional basis', () => {
  check('ODDLPRICE(Inputs!L1+90,Inputs!L2,Inputs!L1,0.12,0.24,Inputs!N1,1,0.9)', 97, 1e-12);
});

// ECMA-376 Part 1, 18.17.7.244.
test('ODDLYIELD finds the simple yield on a short last coupon', () => {
  check('ODDLYIELD(Inputs!L1+90,Inputs!L2,Inputs!L1,0.12,97,Inputs!N1,1,0)', 0.24, 2e-14, {
    ref: 'N1',
    value: 103,
    after: 0.36,
  });
});
test('ODDLYIELD uses the default day count without a basis', () => {
  check('ODDLYIELD(Inputs!L1+90,Inputs!L2,Inputs!L1,0.12,97,Inputs!N1,1)', 0.24, 2e-14);
});
test('ODDLYIELD uses the default day count with an empty basis', () => {
  check('ODDLYIELD(Inputs!L1+90,Inputs!L2,Inputs!L1,0.12,97,Inputs!N1,1,)', 0.24, 2e-14);
});
test('ODDLYIELD reads the same dates in the 1904 system', () => {
  check(
    'ODDLYIELD(Inputs!L1+90,Inputs!L2,Inputs!L1,0.12,97,Inputs!N1,1,0)',
    0.24,
    2e-14,
    undefined,
    true
  );
});
test('ODDLYIELD truncates the supplied fractional basis', () => {
  check('ODDLYIELD(Inputs!L1+90,Inputs!L2,Inputs!L1,0.12,97,Inputs!N1,1,0.9)', 0.24, 2e-14);
});

// ECMA-376 Part 1, 18.17.7.257.
// The two discounted payments are 10/1.25 and 110/1.25².
test('PRICE discounts a coupon and redemption over two years', () => {
  check('PRICE(Inputs!L1,Inputs!L5,0.1,Inputs!M2,100,1,0)', 78.4, 1e-12, {
    ref: 'M2',
    value: 0.1,
    after: 100,
  });
});
test('The PRICE uses the default day count without a basis', () => {
  check('PRICE(Inputs!L1,Inputs!L5,0.1,Inputs!M2,100,1)', 78.4, 1e-12);
});
test('The PRICE uses the default day count with an empty basis', () => {
  check('PRICE(Inputs!L1,Inputs!L5,0.1,Inputs!M2,100,1,)', 78.4, 1e-12);
});
test('The PRICE reads the same dates in the 1904 system', () => {
  check('PRICE(Inputs!L1,Inputs!L5,0.1,Inputs!M2,100,1,0)', 78.4, 1e-12, undefined, true);
});
test('The PRICE truncates the supplied fractional basis', () => {
  check('PRICE(Inputs!L1,Inputs!L5,0.1,Inputs!M2,100,1,0.9)', 78.4, 1e-12);
});

// ECMA-376 Part 1, 18.17.7.258.
test('PRICEDISC saves a one year price below redemption', () => {
  check('PRICEDISC(Inputs!L1,Inputs!L3,Inputs!M2,100,0)', 75, 1e-13, {
    ref: 'M2',
    value: 0.5,
    after: 50,
  });
});
test('PRICEDISC uses the default day count without a basis', () => {
  check('PRICEDISC(Inputs!L1,Inputs!L3,Inputs!M2,100)', 75, 1e-13);
});
test('PRICEDISC uses the default day count with an empty basis', () => {
  check('PRICEDISC(Inputs!L1,Inputs!L3,Inputs!M2,100,)', 75, 1e-13);
});
test('PRICEDISC takes the first basis in a constant array', () => {
  check('PRICEDISC(Inputs!L1,Inputs!L3,Inputs!M2,100,{0,5})', 75, 1e-13);
});
test('PRICEDISC truncates the supplied fractional basis', () => {
  check('PRICEDISC(Inputs!L1,Inputs!L3,Inputs!M2,100,0.9)', 75, 1e-13);
});

// ECMA-376 Part 1, 18.17.7.259.
test('PRICEMAT deducts accrued interest before saving the price', () => {
  check('PRICEMAT(Inputs!L2,Inputs!L3,Inputs!L1,0.12,Inputs!M2,0)', 112 / 1.125 - 6, 1e-12, {
    ref: 'M2',
    value: 0.5,
    after: 112 / 1.25 - 6,
  });
});
test('PRICEMAT uses the default day count without a basis', () => {
  check('PRICEMAT(Inputs!L2,Inputs!L3,Inputs!L1,0.12,Inputs!M2)', 112 / 1.125 - 6, 1e-12);
});
test('PRICEMAT uses the default day count with an empty basis', () => {
  check('PRICEMAT(Inputs!L2,Inputs!L3,Inputs!L1,0.12,Inputs!M2,)', 112 / 1.125 - 6, 1e-12);
});
test('PRICEMAT takes the first basis in a constant array', () => {
  check('PRICEMAT(Inputs!L2,Inputs!L3,Inputs!L1,0.12,Inputs!M2,{0,5})', 112 / 1.125 - 6, 1e-12);
});
test('PRICEMAT truncates the supplied fractional basis', () => {
  check('PRICEMAT(Inputs!L2,Inputs!L3,Inputs!L1,0.12,Inputs!M2,0.9)', 112 / 1.125 - 6, 1e-12);
});

// ECMA-376 Part 1, 18.17.7.271.
test('RECEIVED saves redemption after discount', () => {
  check('RECEIVED(Inputs!L1,Inputs!L3,75,Inputs!M2,0)', 100, 1e-13, {
    ref: 'M2',
    value: 0.5,
    after: 150,
  });
});
test('RECEIVED uses the default day count without a basis', () => {
  check('RECEIVED(Inputs!L1,Inputs!L3,75,Inputs!M2)', 100, 1e-13);
});
test('RECEIVED uses the default day count with an empty basis', () => {
  check('RECEIVED(Inputs!L1,Inputs!L3,75,Inputs!M2,)', 100, 1e-13);
});
test('RECEIVED takes the first basis in a constant array', () => {
  check('RECEIVED(Inputs!L1,Inputs!L3,75,Inputs!M2,{0,5})', 100, 1e-13);
});
test('RECEIVED truncates the supplied fractional basis', () => {
  check('RECEIVED(Inputs!L1,Inputs!L3,75,Inputs!M2,0.9)', 100, 1e-13);
});

// ECMA-376 Part 1, 18.17.7.353.
test('YIELD finds the positive yield on two annual payments', () => {
  check('YIELD(Inputs!L1,Inputs!L5,0.1,Inputs!N1,100,1,0)', 0.1, 2e-13);
});
test('The YIELD uses the default day count without a basis', () => {
  check('YIELD(Inputs!L1,Inputs!L5,0.1,Inputs!N1,100,1)', 0.1, 2e-13);
});
test('The YIELD uses the default day count with an empty basis', () => {
  check('YIELD(Inputs!L1,Inputs!L5,0.1,Inputs!N1,100,1,)', 0.1, 2e-13);
});
test('The YIELD reads the same dates in the 1904 system', () => {
  check('YIELD(Inputs!L1,Inputs!L5,0.1,Inputs!N1,100,1,0)', 0.1, 2e-13, undefined, true);
});
test('The YIELD truncates the supplied fractional basis', () => {
  check('YIELD(Inputs!L1,Inputs!L5,0.1,Inputs!N1,100,1,0.9)', 0.1, 2e-13);
});

// ECMA-376 Part 1, 18.17.7.354.
test('YIELDDISC saves annual yield on the amount invested', () => {
  check('YIELDDISC(Inputs!L1,Inputs!L3,80,Inputs!N1,0)', 0.25, 1e-15, {
    ref: 'N1',
    value: 120,
    after: 0.5,
  });
});
test('YIELDDISC uses the default day count without a basis', () => {
  check('YIELDDISC(Inputs!L1,Inputs!L3,80,Inputs!N1)', 0.25, 1e-15);
});
test('YIELDDISC uses the default day count with an empty basis', () => {
  check('YIELDDISC(Inputs!L1,Inputs!L3,80,Inputs!N1,)', 0.25, 1e-15);
});
test('YIELDDISC takes the first basis in a constant array', () => {
  check('YIELDDISC(Inputs!L1,Inputs!L3,80,Inputs!N1,{0,5})', 0.25, 1e-15);
});
test('YIELDDISC truncates the supplied fractional basis', () => {
  check('YIELDDISC(Inputs!L1,Inputs!L3,80,Inputs!N1,0.9)', 0.25, 1e-15);
});

// ECMA-376 Part 1, 18.17.7.355.
test('YIELDMAT uses accrued interest in the amount paid', () => {
  check('YIELDMAT(Inputs!L2,Inputs!L3,Inputs!L1,0.12,Inputs!N1,0)', 12 / 106, 1e-14, {
    ref: 'N1',
    value: 94,
    after: 0.24,
  });
});
test('YIELDMAT uses the default day count without a basis', () => {
  check('YIELDMAT(Inputs!L2,Inputs!L3,Inputs!L1,0.12,Inputs!N1)', 12 / 106, 1e-14);
});
test('YIELDMAT uses the default day count with an empty basis', () => {
  check('YIELDMAT(Inputs!L2,Inputs!L3,Inputs!L1,0.12,Inputs!N1,)', 12 / 106, 1e-14);
});
test('YIELDMAT takes the first basis in a constant array', () => {
  check('YIELDMAT(Inputs!L2,Inputs!L3,Inputs!L1,0.12,Inputs!N1,{0,5})', 12 / 106, 1e-14);
});
test('YIELDMAT truncates the supplied fractional basis', () => {
  check('YIELDMAT(Inputs!L2,Inputs!L3,Inputs!L1,0.12,Inputs!N1,0.9)', 12 / 106, 1e-14);
});
