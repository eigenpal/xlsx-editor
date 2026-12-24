/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// ECMA-376 Part 1, 18.17.2.4, 18.17.2.7 and 18.17.4.1.
// Test x:v (ST_Xstring, 18.3.1.96) in saved and recalculated rows.
import { test } from 'bun:test';
import { check } from './writer-functions';
test('The FORECAST.ETS function projects a linear series one step', () => {
  check('FORECAST.ETS(5,{2;4;6;8},{1;2;3;4})', 10);
});

test('The FORECAST.ETS function keeps unsorted observations paired with their dates', () => {
  check('FORECAST.ETS(6,{6;2;8;4},{3;1;4;2})', 12);
});

test('The FORECAST.ETS function keeps a negative constant series', () => {
  check('FORECAST.ETS(10,{-7;-7;-7;-7},{1;2;3;4})', -7);
});

test('The FORECAST.ETS function supports several full steps in the future', () => {
  check('FORECAST.ETS(10,{2;4;6;8},{1;2;3;4},0)', 20);
});

test('The FORECAST.ETS function recognizes a repeating sequence with drift', () => {
  check('FORECAST.ETS(7,{10;20;12;22;14;24},{1;2;3;4;5;6})', 16);
});

test('The FORECAST.ETS function uses the specified seasonal phase after the next cycle', () => {
  check('FORECAST.ETS(10,{10;20;12;22;14;24},{1;2;3;4;5;6},2)', 28);
});

test('The FORECAST.ETS function can interpolate a single internal gap', () => {
  check('FORECAST.ETS(5,{3;6;12},{1;2;4},0,1)', 15);
});

test('The FORECAST.ETS function uses zero for a gap when requested', () => {
  check('FORECAST.ETS(5,{-2;2;4},{1;3;4},0,0)', 6);
});

test('The FORECAST.ETS function uses an explicit mean for duplicate times', () => {
  check('FORECAST.ETS(5,{1;3;4;6;8},{1;1;2;3;4},0,1,1)', 10);
});

test('The FORECAST.ETS function adds repeated observations before projecting', () => {
  check('FORECAST.ETS(5,{1;1;4;6;8},{1;1;2;3;4},0,1,7)', 10);
});

test('The FORECAST.ETS function retains the lower repeated value for a minimum', () => {
  check('FORECAST.ETS(5,{2;7;4;6;8},{1;1;2;3;4},0,1,6)', 10);
});

test('The FORECAST.ETS function retains the upper repeated value for a maximum', () => {
  check('FORECAST.ETS(5,{2;-7;4;6;8},{1;1;2;3;4},0,1,4)', 10);
});

test('The FORECAST.ETS function selects the middle of three repeated values', () => {
  check('FORECAST.ETS(5,{1;2;9;4;6;8},{1;1;1;2;3;4},0,1,5)', 10);
});

test('The FORECAST.ETS function counts observations in each period', () => {
  check('FORECAST.ETS(4,{5;6;4;3;2;7},{1;2;2;3;3;3},0,1,2)', 4);
});

test('The FORECAST.ETS function counts all nonempty values', () => {
  check('FORECAST.ETS(4,{5;6;4;3;2;7},{1;2;2;3;3;3},0,1,3)', 4);
});

test('The FORECAST.ETS function uses referenced numeric observations', () => {
  check('FORECAST.ETS(8,Inputs!C2:C7,{2;3;4;5;6;7})', 17);
});

test('The FORECAST.ETS function projects a fractional step on a regular scale', () => {
  check('FORECAST.ETS(2.5,{1;2;3;4},{0.5;1;1.5;2},0)', 5);
});

test('The FORECAST.ETS function handles unequal month lengths for matching month ends', () => {
  check('FORECAST.ETS(45443,{2;4;6;8},{45322;45351;45382;45412})', 10);
});

test('The FORECAST.ETS function returns the last observation at its date', () => {
  check('FORECAST.ETS(4,{2;4;6;8},{1;2;3;4})', 8);
});

test('The FORECAST.ETS function rejects a target before the final observation', () => {
  check('FORECAST.ETS(2,{2;4;6;8},{1;2;3;4})', { kind: 'error', code: '#NUM!' });
});

test('The FORECAST.ETS function rejects more than thirty percent missing data', () => {
  check('FORECAST.ETS(7,{2;4;12},{1;2;6})', { kind: 'error', code: '#NUM!' });
});

test('The FORECAST.ETS function rejects a missing observation pair', () => {
  check('FORECAST.ETS(7,{2;4;12},{1;2})', { kind: 'error', code: '#N/A' });
});

test('The FORECAST.ETS function rejects irregular positions', () => {
  check('FORECAST.ETS(10,{3;4;5},{1;4;8})', { kind: 'error', code: '#NUM!' });
});

test('The FORECAST.ETS function rejects excessive seasonal periods', () => {
  check('FORECAST.ETS(6,{2;4;6;8},{1;2;3;4},8761)', { kind: 'error', code: '#NUM!' });
});

test('The FORECAST.ETS function rejects fractional periods', () => {
  check('FORECAST.ETS(6,{2;4;6;8},{1;2;3;4},1.5)', { kind: 'error', code: '#NUM!' });
});

test('The FORECAST.ETS function rejects an unknown fill mode', () => {
  check('FORECAST.ETS(6,{2;4;6;8},{1;2;3;4},0,2)', { kind: 'error', code: '#NUM!' });
});

test('The FORECAST.ETS function rejects unknown aggregation methods', () => {
  check('FORECAST.ETS(6,{2;4;6;8},{1;2;3;4},0,0,8)', { kind: 'error', code: '#NUM!' });
});

test('The FORECAST.ETS function retains the first error in the amounts', () => {
  check('FORECAST.ETS(6,{1;2;#DIV/0!;4},{1;2;3;4})', { kind: 'error', code: '#DIV/0!' });
});

test('The FORECAST.ETS.SEASONALITY function detects the period of a repeated pattern', () => {
  check('FORECAST.ETS.SEASONALITY({1;2;3;1;2;3;1;2;3},{1;2;3;4;5;6;7;8;9})', 3);
});

test('The FORECAST.ETS.SEASONALITY function detects a period after removing drift', () => {
  check('FORECAST.ETS.SEASONALITY({10;20;12;22;14;24},{1;2;3;4;5;6})', 2);
});

test('The FORECAST.ETS.SEASONALITY function finds no cycle in a straight line', () => {
  check('FORECAST.ETS.SEASONALITY({2;4;6;8},{1;2;3;4})', 0);
});

test('The FORECAST.ETS.SEASONALITY function recognizes a constant signal', () => {
  check('FORECAST.ETS.SEASONALITY({5;5;5;5},{1;2;3;4})', 0);
});

test('The FORECAST.ETS.SEASONALITY function checks the order after sorting', () => {
  check('FORECAST.ETS.SEASONALITY({8;2;8;2},{4;1;2;3})', 2);
});

test('The FORECAST.ETS.SEASONALITY function rejects unequal lengths', () => {
  check('FORECAST.ETS.SEASONALITY({1;2},{1;2;3;4})', { kind: 'error', code: '#N/A' });
});

test('The FORECAST.ETS.SEASONALITY function rejects a zero width timeline', () => {
  check('FORECAST.ETS.SEASONALITY({1;2},{2;2})', { kind: 'error', code: '#NUM!' });
});

test('The FORECAST.ETS.SEASONALITY function propagates a timeline error', () => {
  check('FORECAST.ETS.SEASONALITY({1;2;3},{2;#REF!;4})', { kind: 'error', code: '#REF!' });
});

test('The FORECAST.ETS.CONFINT function returns zero radius for exact linear observations', () => {
  check('FORECAST.ETS.CONFINT(5,{2;4;6;8},{1;2;3;4})', 0);
});

test('The FORECAST.ETS.CONFINT function returns zero radius for a repeated signal', () => {
  check('FORECAST.ETS.CONFINT(10,{1;2;3;1;2;3;1;2;3},{1;2;3;4;5;6;7;8;9},0.9,3)', 0);
});

test('The FORECAST.ETS.CONFINT function accepts a custom confidence level with explicit missing options', () => {
  check('FORECAST.ETS.CONFINT(7,{10;20;12;22;14;24},{1;2;3;4;5;6},0.8,,1,0)', 0);
});

test('The FORECAST.ETS.CONFINT function rejects a confidence level of zero', () => {
  check('FORECAST.ETS.CONFINT(5,{2;4;6;8},{1;2;3;4},0)', { kind: 'error', code: '#NUM!' });
});

test('The FORECAST.ETS.CONFINT function rejects a confidence level of one', () => {
  check('FORECAST.ETS.CONFINT(5,{2;4;6;8},{1;2;3;4},1)', { kind: 'error', code: '#NUM!' });
});

test('The FORECAST.ETS.CONFINT function rejects a confidence level above one', () => {
  check('FORECAST.ETS.CONFINT(5,{2;4;6;8},{1;2;3;4},1.01)', { kind: 'error', code: '#NUM!' });
});

test('The FORECAST.ETS.CONFINT function propagates missing data errors', () => {
  check('FORECAST.ETS.CONFINT(5,NA(),{1;2;3;4})', { kind: 'error', code: '#N/A' });
});

test('The FORECAST.ETS.STAT function measures the interval between consecutive observations', () => {
  check('FORECAST.ETS.STAT({8;4;7;9},{6;4;2;8},8)', 2);
});

test('The FORECAST.ETS.STAT function reports a fractional interval', () => {
  check('FORECAST.ETS.STAT({2;3;5;6},{1;1.25;1.5;1.75},8)', 0.25);
});

test('The FORECAST.ETS.STAT function reports no seasonal coefficient without a cycle', () => {
  check('FORECAST.ETS.STAT({2;4;6;8},{1;2;3;4},3,0)', 0);
});

test('The FORECAST.ETS.STAT function measures an exact scaled error', () => {
  check('FORECAST.ETS.STAT({2;4;6;8},{1;2;3;4},4)', 0);
});

test('The FORECAST.ETS.STAT function measures an exact proportional error', () => {
  check('FORECAST.ETS.STAT({10;20;12;22;14;24},{1;2;3;4;5;6},5)', 0);
});

test('The FORECAST.ETS.STAT function measures an exact mean absolute error', () => {
  check('FORECAST.ETS.STAT({10;20;12;22;14;24},{1;2;3;4;5;6},6)', 0);
});

test('The FORECAST.ETS.STAT function measures an exact root mean square error', () => {
  check('FORECAST.ETS.STAT({10;20;12;22;14;24},{1;2;3;4;5;6},7)', 0);
});

test('The FORECAST.ETS.STAT function rejects a missing statistic number', () => {
  check('FORECAST.ETS.STAT({2;4;6;8},{1;2;3;4},0)', { kind: 'error', code: '#NUM!' });
});

test('The FORECAST.ETS.STAT function rejects an out of range statistic number', () => {
  check('FORECAST.ETS.STAT({2;4;6;8},{1;2;3;4},9)', { kind: 'error', code: '#NUM!' });
});

test('The FORECAST.ETS.STAT function rejects a fractional statistic number', () => {
  check('FORECAST.ETS.STAT({2;4;6;8},{1;2;3;4},3.5)', { kind: 'error', code: '#NUM!' });
});
