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
import { financeRows } from './xlsx-finance-cases.mjs';

const money = .005000001;
const price = .00005000001;
const rate = .000000500001;
const singleCoupon = 103 / 1.025 - 1.5;
const shortBond = 'DATE(2024,7,15),DATE(2024,10,15),0.06';
const longFirst = 'DATE(2024,1,1),DATE(2026,9,1),DATE(2023,12,1),DATE(2024,9,1),0.08';
// One and a half coupons accrue before the first payment, four thirds of a period from settlement.
const longFirstPrice = 6 / 1.03 ** (4 / 3) + 4 / 1.03 ** (7 / 3) + 4 / 1.03 ** (10 / 3)
  + 4 / 1.03 ** (13 / 3) + 104 / 1.03 ** (16 / 3) - 4 / 6;
const accruedLongLast = 27 / 182;
const fullLongLast = 24 + 137 / 182;
const longLastPrice = (100 + 3.925 * fullLongLast) / (1 + .03125 * (fullLongLast - accruedLongLast)) - 3.925 * accruedLongLast;
const longLastYield = ((100 + 2.875 * (24 + 136 / 180)) / (84.5 + 2.875 * 26 / 180) - 1) * 2 / (24 + 110 / 180);
const sale = "'Bond inputs'!A2,'Bond inputs'!B2,'Bond inputs'!C2,'Bond inputs'!D2,100,2,0";

const regular = [
  ['V285', [['PRICE(DATE(2008,2,15),DATE(2017,11,15),0.0575,0.065,100,2,0)', 94.6344, price],
    [`PRICE(${shortBond},0.1,100,2)`, singleCoupon], ['PRICE(DATE(2024,1,1),DATE(2026,1,1),0.05,0,100,2)', 110]]],
  ['V381', [['YIELD(DATE(2008,2,15),DATE(2016,11,15),0.0575,95.04287,100,2,0)', .065, rate],
    [`YIELD(${shortBond},PRICE(${shortBond},0.1,100,2),100,2)`, .1],
    [`YIELD(${shortBond},110,100,2)`, (103 / 111.5 - 1) * 4]]],
  ['Bond limits', [
    [`PRICE(${sale})`, 94.6344, price], [`YIELD(DATE(2008,2,15),DATE(2017,11,15),0.0575,PRICE(${sale}),100,2)`, .065],
    ['PRICE(DATE(2008,2,15)+0.75,DATE(2017,11,15)+0.25,0.0575,0.065,100,2.9,0.9)', 94.6344, price],
    [`PRICE(${shortBond},-0.1,100,2)`, '#NUM!'], [`YIELD(${shortBond},0,100,2)`, '#NUM!'],
    [`PRICE(${shortBond},0.1,0,2)`, '#NUM!'], [`PRICE(${shortBond},0.1,100,3)`, '#NUM!'],
    [`PRICE(${shortBond},0.1,100,2,5)`, '#NUM!'], ['PRICE(44123,44122,.06,.1,100,2)', '#NUM!'],
    ['PRICE(-1,44122,.06,.1,100,2)', '#NUM!'], ['PRICE("unavailable",44122,.06,.1,100,2)', '#VALUE!'],
  ]],
];

const discount = [
  ['V031', [['ACCRINTM(DATE(2006,3,1),DATE(2006,5,1),0.1,1100,0)', 18.3333333333333],
    ['ACCRINTM(DATE(2006,3,1),DATE(2006,5,1),0.1)', 50 / 3],
    ['ACCRINTM(DATE(2006,3,1),DATE(2006,5,1),0.1,,0)', 50 / 3]]],
  ['V119', [['DISC(DATE(2007,1,25),DATE(2007,6,15),97.975,100,1)', .05242, rate],
    ['DISC(DATE(2024,2,28),DATE(2024,3,2),99,100,1)', .01 * 366 / 3],
    ['DISC(DATE(2024,5,1),DATE(2024,5,11),99,100,1)', .01 * 365 / 10]]],
  ['V199', [['INTRATE(DATE(2008,2,15),DATE(2008,5,15),1000000,1014420,2)', .05768, rate]]],
  ['V286', [['PRICEDISC(DATE(2008,2,16),DATE(2008,3,1),0.0525,100,2)', 99.7958, price]]],
  ['V287', [['PRICEMAT(DATE(2008,2,15),DATE(2008,4,13),DATE(2007,11,11),0.061,0.061,0)', 99.9845, price]]],
  ['V299', [['RECEIVED(DATE(2008,2,15),DATE(2008,5,15),1000000,0.0575,2)', 1014584.65, money]]],
  ['V346', [['TBILLEQ(DATE(2008,3,31),DATE(2008,6,1),0.0914)', .094151, rate]]],
  ['V347', [['TBILLPRICE(DATE(2008,3,31),DATE(2008,6,1),0.09)', 98.45, price]]],
  ['V348', [['TBILLYIELD(DATE(2008,3,31),DATE(2008,6,1),98.45)', .091417, rate]]],
  ['V382', [['YIELDDISC(DATE(2008,2,16),DATE(2008,3,1),99.795,100,2)', .052823, rate]]],
  ['V383', [['YIELDMAT(DATE(2008,3,15),DATE(2008,11,3),DATE(2007,11,8),0.0625,100.0123,0)', .060954, rate]]],
  ['Discount limits', [
    ['RECEIVED(DATE(2024,1,1),DATE(2025,1,1),1000,1)', '#NUM!'], ['DISC(45000,45001,0,100)', '#NUM!'],
    ['TBILLPRICE(DATE(2024,1,1),DATE(2025,1,1),0.05)', 100 * (1 - .05 * 366 / 360)],
    ['TBILLYIELD(DATE(2024,1,1),DATE(2025,1,2),98)', '#NUM!'], ['TBILLPRICE(45000,45000,0.05)', '#NUM!'],
    ['TBILLPRICE(45000,45100,3.7)', -100 * 10 / 360], ['TBILLPRICE(45000,45100,0)', '#NUM!'],
    ['TBILLEQ(45000,45000,0.05)', .05 * 365 / 360], ['TBILLEQ(45000,45100,3.6)', '#DIV/0!'],
    ['PRICEMAT(45000,45100,44900,.06,-.1)', '#NUM!'], ['YIELDMAT(45000,45100,45001,.06,100)', '#NUM!'],
    ['ACCRINTM(45000,45000,.06)', '#NUM!'],
    ['YIELDDISC(45000,45100,PRICEDISC(45000,45100,.03,100,3),100,3)', .03 / (1 - .03 * 100 / 365)],
    ['DISC(DATE(2024,1,31),DATE(2024,3,31),99,100,4)', .06],
    ['YIELDMAT(45000,45100,44900,.06,PRICEMAT(45000,45100,44900,.06,.05,3),3)', .05],
  ]],
];

const odd = [
  ['V030', [['ACCRINT(DATE(2006,3,1),DATE(2006,9,1),DATE(2006,5,1),0.1,1100,2,0)', 18.33, money],
    ['ACCRINT(DATE(2006,3,1),DATE(2006,9,1),DATE(2006,5,1),0.1,,2,0)', 16.67, money]]],
  ['V269', [['ODDFPRICE(DATE(2008,11,11),DATE(2021,3,1),DATE(2008,10,15),DATE(2009,3,1),0.0785,0.0625,100,2,1)', 113.5977, price],
    [`ODDFPRICE(${longFirst},.06,100,2,0)`, longFirstPrice]]],
  ['V270', [['ODDFYIELD(DATE(2008,11,11),DATE(2021,3,1),DATE(2008,10,15),DATE(2009,3,1),0.0575,84.5,100,2,0)', .077246, rate],
    [`ODDFYIELD(${longFirst},ODDFPRICE(${longFirst},.06,100,2,0),100,2,0)`, .06]]],
  // ECMA-376 prints the odd-first dates beside the Microsoft odd-last result for both functions.
  // Keep the correctly paired Microsoft inputs and independently count the printed ECMA date ranges too.
  ['ODDLPRICE example', [['ODDLPRICE(DATE(2008,2,7),DATE(2008,6,15),DATE(2007,10,15),0.0375,0.0405,100,2,0)', 99.8783, price],
    ['ODDLPRICE(DATE(2008,11,11),DATE(2021,3,1),DATE(2008,10,15),0.0785,0.0625,100,2,1)', longLastPrice]]],
  ['ODDLYIELD example', [['ODDLYIELD(DATE(2008,4,20),DATE(2008,6,15),DATE(2007,12,24),0.0375,99.875,100,2,0)', .045192, rate],
    ['ODDLYIELD(DATE(2008,11,11),DATE(2021,3,1),DATE(2008,10,15),0.0575,84.5,100,2,0)', longLastYield]]],
  ['Odd coupon limits', [
    ['ACCRINT(DATE(2024,1,1),DATE(2024,7,1),DATE(2024,10,1),.06,1000,2,0,TRUE)', 45],
    ['ACCRINT(DATE(2024,1,1),DATE(2024,7,1),DATE(2024,10,1),.06,1000,2,0,FALSE)', 15],
    ['ACCRINT(DATE(2024,1,1),DATE(2024,7,1),DATE(2024,4,1),.06,1000,2,0,FALSE)', 15],
    ['ACCRINT(45000,45100,45000,.06,1000,2)', '#NUM!'],
    ['ODDFPRICE(45000,45360,44900,45000,.04,.05,100,2)', '#NUM!'],
    ['ODDLPRICE(45000,45100,45000,.04,.05,100,2)', '#NUM!'],
    ['ODDLPRICE(DATE(2024,7,15),DATE(2024,10,15),DATE(2024,7,1),.06,.05,100,2,4)',
      (100 + 3 * 104 / 180) / (1 + .025 * 90 / 180) - 3 * 14 / 180],
  ]],
];

export const xlsxSecuritiesSheets = [['Coupon bonds', regular], ['Discount securities', discount], ['Irregular coupons', odd]];
export const securityRows = financeRows;
export const securitiesFixture = 'xlsx-19-bonds-and-treasury-securities.xlsx';
