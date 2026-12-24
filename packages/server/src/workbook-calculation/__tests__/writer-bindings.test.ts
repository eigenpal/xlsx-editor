/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// ECMA-376 Part 1, 18.17.2.4 and 18.17.2.5. These extensions use
// x:f (CT_CellFormula, 18.3.1.40) and x:v (ST_Xstring, 18.3.1.96).
// Check the value before and after saving each formula, including its spelling.
import { test } from 'bun:test';
import { check } from './writer-functions';

test('The LET function uses an earlier variable in the next assignment', () => {
  check('LET(xx,2,yy,xx*4,xx+yy)', 10);
});

test('The LET function shadows only after reading an initializer', () => {
  check('LET(xx,2,LET(xx,xx+3,xx*xx)+xx)', 27);
});

test('The LET function retains case insensitive local names', () => {
  check('LET(xx,3,YY,xx+1,yy*XX)', 12);
});

test('The LET function accepts stored parameter prefixes', () => {
  check('_xlfn.LET(_xlpm.net,5,_xlpm.tax,0.25,_xlpm.net*(1+_xlpm.tax))', 6.25);
});

test('The LET function retains a full block for two distinct consumers', () => {
  check('LET(x,SEQUENCE(3,2),SUM(x)+ROWS(x))', 24);
});

test('The LET function captures the values available at definition time', () => {
  check('LET(m,3,fn,LAMBDA(x,x*m),LET(m,10,fn(m)))', 30);
});

test('The LET function keeps a calculation error from its final expression', () => {
  check('LET(x,1,1/0)', { kind: 'error', code: '#DIV/0!' });
});

test('The LAMBDA function applies its immediate argument list', () => {
  check('LAMBDA(value,value*2)(3)', 6);
});

test('The LAMBDA function keeps the stored spelling of private parameters', () => {
  check('_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1)(3)', 4);
});

test('The LAMBDA function evaluates the argument in the calling scope', () => {
  check('LAMBDA(x,LAMBDA(y,x+y)(3))(4)', 7);
});

test('The LAMBDA function can receive another function as a parameter', () => {
  check('LAMBDA(xx,xx(6))(LAMBDA(arg,arg*3))', 18);
});

test('The LAMBDA function calls its local name with a smaller argument', () => {
  check('LET(fact,LAMBDA(n,IF(n<2,1,n*fact(n-1))),fact(6))', 720);
});

test('The LAMBDA function accepts an empty argument list for a constant', () => {
  check('LAMBDA(42)()', 42);
});

test('The LAMBDA function rejects an extra argument', () => {
  check('LET(fn,LAMBDA(z,z*2),fn(2,3))', { kind: 'error', code: '#VALUE!' });
});

test('The ISOMITTED function distinguishes an empty slot from zero', () => {
  check('LAMBDA(x,y,ISOMITTED(y))(8,0)', false);
});

test('The ISOMITTED function recognizes an omitted first parameter', () => {
  check('LAMBDA(x,y,ISOMITTED(x))(,1)', true);
});

test('The ISOMITTED function can select a default in the function body', () => {
  check('LAMBDA(x,y,IF(ISOMITTED(y),x,x+y))(8,)', 8);
});

test('The MAP function combines matching positions from two arrays', () => {
  check('SUM(MAP({1,2;3,4},{5,6;7,8},LAMBDA(x,y,x*y)))', 70);
});

test('The MAP function takes its local function from a previous declaration', () => {
  check('LET(x,4,fn,LAMBDA(y,y+x),SUM(MAP({1,2},fn)))', 11);
});

test('The MAP function passes each cell in a worksheet range', () => {
  check('SUM(MAP(Rates!A1:E1,LAMBDA(price,price*2)))', 10);
});

test('The MAP function uses an outer value in every invocation', () => {
  check('LET(x,7,SUM(MAP({1,2},LAMBDA(y,x*y))))', 21);
});

test('The MAP function reads both stored function prefixes', () => {
  check('SUM(_xlfn.MAP({1,2},_xlfn.LAMBDA(_xlpm.a,_xlpm.a+2)))', 7);
});

test('The MAP function reports inputs of different sizes', () => {
  check('SUM(MAP({1,2},{2,3,4},LAMBDA(x,y,x+y)))', { kind: 'error', code: '#VALUE!' });
});

test('The MAP function retains a division error in one output item', () => {
  check('SUM(MAP({1,2;3,4},LAMBDA(item,IF(item=3,1/0,item))))', { kind: 'error', code: '#DIV/0!' });
});

test('The BYCOL function passes complete columns to the largest value calculation', () => {
  check('SUM(BYCOL({1,2;3,4},LAMBDA(col,MAX(col))))', 7);
});

test('The BYCOL function retains worksheet range positions for each column', () => {
  check('SUM(BYCOL(Rates!A1:E3,LAMBDA(vector,MAX(vector))))', 28);
});

test('The BYROW function passes complete rows to the largest value calculation', () => {
  check('SUM(BYROW({1,2;3,4},LAMBDA(rr,MAX(rr))))', 6);
});

test('The BYROW function skips text inside a row sum', () => {
  check('SUM(BYROW(Rates!A1:E3,LAMBDA(line,SUM(line))))', 33);
});

test('The MAKEARRAY function supplies one based row and column positions', () => {
  check('SUM(MAKEARRAY(3,4,LAMBDA(rr,cc,10*rr+cc)))', 270);
});

test('The MAKEARRAY function counts the diagonal of a rectangular block', () => {
  check('SUM(MAKEARRAY(2,3,LAMBDA(i,j,IF(i=j,1,0))))', 2);
});

test('The MAKEARRAY function refuses a rectangle with zero rows', () => {
  check('SUM(MAKEARRAY(0,3,LAMBDA(i,j,i+j)))', { kind: 'error', code: '#VALUE!' });
});

test('The REDUCE function starts with the supplied accumulator', () => {
  check('REDUCE(10,{1,2,3},LAMBDA(total,x,total+x))', 16);
});

test('The REDUCE function computes a product over a range', () => {
  check('REDUCE(1,Rates!A3:E3,LAMBDA(a,b,a*b))', 2310);
});

test('The SCAN function returns the accumulator after each addition', () => {
  check('SUM(SCAN(0,{1,2,3},LAMBDA(total,x,total+x)))', 10);
});

test('The SCAN function takes the first position when the accumulator is absent', () => {
  check('SUM(SCAN(,{1,2,3},LAMBDA(total,x,total*x)))', 9);
});

test('The SCAN function counts positions in row order', () => {
  check('INDEX(SCAN(0,{1,2;3,4},LAMBDA(x,y,x+y)),2,1)', 6);
});

test('The SCAN function retains all products through the last worksheet value', () => {
  check('SUM(SCAN(1,Rates!A3:E3,LAMBDA(a,b,a*b)))', 2558);
});
