/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
const orchard = 'Orchard!A4:E10';
const trees = 'Orchard!A1:A3';
const apple = 'Orchard!A1:A2';
const tallApple = 'Orchard!A1:B2';
const midApple = 'Orchard!A1:F2';
const inventory = 'Inventory!A4:F12';
const rules = name => `Filters!${name}1:${name}2`;

const reference = [
  ['V105', [[`DAVERAGE(${orchard},"Yield",${tallApple})`, 12], [`DAVERAGE(${orchard},3,${orchard})`, 13]]],
  ['V109', [[`DCOUNT(${orchard},"Age",${midApple})`, 1]]],
  ['V110', [[`DCOUNTA(${orchard},"Profit",${midApple})`, 1]]],
  ['V118', [[`DGET(Orchard!A4:E7,"Yield",${apple})`, 14]]],
  ['V120', [[`DMAX(${orchard},"Profit",${trees})`, 105]]],
  ['V121', [[`DMIN(${orchard},"Profit",${tallApple})`, 75]]],
  ['V125', [[`DPRODUCT(${orchard},"Yield",${tallApple})`, 140]]],
  ['V126', [[`DSTDEV(${orchard},"Yield",${trees})`, Math.sqrt(8.8)]]],
  ['V127', [[`DSTDEVP(${orchard},"Yield",${trees})`, Math.sqrt(7.04)]]],
  ['V128', [[`DSUM(${orchard},"Profit",${apple})`, 225], [`DSUM(${orchard},"Profit",${midApple})`, 75]]],
  ['V130', [[`DVAR(${orchard},"Yield",${trees})`, 8.8]]],
  ['V131', [[`DVARP(${orchard},"Yield",${trees})`, 7.04]]],
];

const semantics = [
  ['Text matching', [
    [`DSUM(${inventory},"UNITS",${rules('A')})`, 36],
    [`DSUM(${inventory},2,${rules('B')})`, 22],
    [`DGET(${inventory},"Item",${rules('C')})`, 'Pear?'],
    [`DCOUNTA(${inventory},,${rules('D')})`, 3],
    [`DCOUNTA(${inventory},,${rules('E')})`, 1],
    [`DCOUNTA(${inventory},,${rules('Q')})`, 1],
  ]],
  ['Record and field counts', [
    [`DCOUNT(${inventory},,${rules('F')})`, 8],
    [`DCOUNTA(${inventory},,${rules('F')})`, 8],
    [`DCOUNT(${inventory},"Units",${rules('F')})`, 6],
    [`DCOUNTA(${inventory},"Units",${rules('F')})`, 8],
    [`DCOUNTA(${inventory},"Note",${rules('F')})`, 6],
    [`DCOUNT(${inventory},,${rules('G')})`, 3],
    [`DCOUNT(${inventory},,${rules('H')})`, 5],
  ]],
  ['Typed criteria', [
    [`DCOUNT(${inventory},,${rules('I')})`, 3],
    [`DCOUNT(${inventory},,${rules('J')})`, 6],
    [`DMAX(${inventory},"Cost",Filters!K1:L2)`, 16],
    [`DSUM(${inventory},"Cost",Filters!K4:L6)`, 12],
    [`DGET(${inventory},"Note",${rules('M')})`, 'reserved'],
    [`DGET(${inventory},"Note",${rules('P')})`, 0],
  ]],
  ['Formula and named criteria', [
    [`DSUM(${orchard},"Yield",Orchard!H1:H2)`, 34],
    [`DCOUNT(${inventory},,Inventory!H1:H2)`, 1],
    [`DSUM(${orchard},"Profit",AppleRules)`, 225],
    [`DCOUNT(OrchardRows,,AppleRules)`, 3],
  ]],
  ['Error and empty results', [
    [`DGET(${orchard},"Yield",${apple})`, '#NUM!'],
    [`DGET(${inventory},"Note",${rules('N')})`, '#VALUE!'],
    [`DSTDEV(${inventory},"Units",${rules('M')})`, '#DIV/0!'],
    [`DSTDEVP(${inventory},"Units",${rules('M')})`, 0],
    [`DAVERAGE(${inventory},"Units",${rules('N')})`, '#DIV/0!'],
    [`DSUM(${inventory},"Units",${rules('N')})`, 0],
    [`DPRODUCT(${inventory},"Units",${rules('N')})`, 0],
    [`DSUM(${inventory},"Units",${rules('O')})`, '#N/A'],
    [`DSUM(${inventory},"Absent",${rules('F')})`, '#VALUE!'],
    [`DMIN(${inventory},7,${rules('F')})`, '#VALUE!'],
    [`DCOUNT(${inventory},,Filters!A1)`, '#VALUE!'],
  ]],
];

export const xlsxDatabaseSheets = [['Reference cases', reference], ['Filter behavior', semantics]];
export { financeRows as databaseRows } from './xlsx-finance-cases.mjs';
