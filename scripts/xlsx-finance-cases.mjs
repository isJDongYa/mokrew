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
const money = .005000001;
const rate = 5e-7;

const cash = [
  ['V100', [['CUMIPMT(0.09/12,30*12,125000,13,24,0)', -11135.23, money], ['CUMIPMT(0.09/12,30*12,125000,1,1,0)', -937.5, money]]],
  ['V101', [['CUMPRINC(0.09/12,30*12,125000,13,24,0)', -934.11, money], ['CUMPRINC(0.09/12,30*12,125000,1,1,0)', -68.28, money]]],
  ['V123', [['DOLLARDE(1.02,16)', 1.125], ['DOLLARDE(1.1,32)', 1.3125]]],
  ['V124', [['DOLLARFR(1.125,16)', 1.02], ['DOLLARFR(1.125,32)', 1.04]]],
  ['V134', [['EFFECT(0.0525,4)', .053543, rate]]],
  ['V157', [['FV(0.12/12,12,-1000)', 12682.5, money], ['FV(0.11/12,35,-2000,,1)', 82846.25, money],
    ['FV(0.06/12,12,-100,-1000,1)', 2301.4, money]]],
  ['V158', [['FVSCHEDULE(1,{0.09,0.11,0.1})', 1.33089]]],
  ['V200', [['IPMT(0.1/12,1*3,3,8000)', -22.41, money], ['IPMT(0.1,3,3,8000)', -292.45, money]]],
  ['V201', [['IRR({-70000,12000,15000,18000,21000})', -.021245, rate], ['IRR({-70000,12000,15000,18000,21000,26000})', .086631, rate],
    ['IRR({-70000,12000,15000},-0.1)', -.443507, rate]]],
  ['V212', [['ISPMT(0.1/12,1,3*12,8000000)', -64814.81, money], ['ISPMT(0.1,1,3,8000000)', -533333.33, money]]],
  ['V244', [['MIRR({-120000,39000,30000,21000,37000,46000},0.1,0.12)', .126094, rate],
    ['MIRR({-120000,39000,30000,21000},0.1,0.12)', -.048045, rate], ['MIRR({-120000,39000,30000,21000,37000,46000},0.1,0.14)', .134759, rate]]],
  ['V256', [['NOMINAL(0.053543,4)', .0525, rate]]],
  ['V263', [['NPER(0.12/12,-100,-1000,10000,1)', 59.67, money], ['NPER(0.12/12,-100,-1000)', -9.58, money]]],
  ['V264', [['NPV(0.1,-10000,3000,4200,6800)', 1188.44, money]]],
  ['V281', [['PMT(0.08/12,10,10000)', -1037.03, money], ['PMT(0.08/12,10,10000,0,1)', -1030.16, money]]],
  ['V284', [['PPMT(0.1/12,1,2*12,2000)', -75.62, money], ['PPMT(0.08,10,10,200000)', -27598.05, money]]],
  ['V291', [['PV(0.08/12,12*20,500,,0)', -59777.15, money]]],
  ['V298', [['RATE(4*12,-200,8000)', .007701, rate], ['RATE(4*12,-200,8000)*12', .092418, rate]]],
  ['V377', [["XIRR({-10000,2750,4250,3250,2750},'Cash inputs'!A2:E2,0.1)", .3734, 5e-5]]],
  ['V378', [["XNPV(0.09,{-10000,2750,4250,3250,2750},'Cash inputs'!A2:E2)", 2086.65, money]]],
  ['Cash limits', [
    ['PMT(0,4,1000)', -250], ['PMT(0,0,1000)', '#DIV/0!'], ['FV(0,2,-30,100)', -40], ['PV(0,2,-30,100)', -40],
    ['IPMT(0.05,1,4,1000,0,1)', 0], ['IPMT(0.05,0,4,1000)', '#NUM!'], ['PMT(0.05,4,1000,0,2)', '#NUM!'],
    ['PPMT(0.01,4,12,1000)+IPMT(0.01,4,12,1000)-PMT(0.01,12,1000)', 0, 1e-10],
    ['CUMIPMT(0.04,8,1200,1,1,1)', 0], ['CUMPRINC(0.04,8,1200,1,8,1)', -1200], ['CUMIPMT(0,8,1200,1,2,0)', '#NUM!'],
    ['CUMIPMT(1E-16,100,1000,1,1,0)', -1e-13, 1e-22], ['ISPMT(0.05,0,4,1200)', -60],
    ['PPMT(0.05,5,4,1200)', '#NUM!'], ['PV(0.05,2,100,0,5)', '#NUM!'], ['RATE(12,1,100)', '#NUM!'],
    ['RATE(12,-100,1200)', 0, 1e-10], ['RATE(2,-5,10,0,0,-0.1)', 0, 1e-10],
    ['IRR({-100,110})', .1, 1e-10], ['IRR({-110,100})', -1 / 11, 1e-10], ['IRR({-1,-2,-3})', '#NUM!'],
    ['IRR({-100,230,-132},0.12)', .1, 1e-10], ['IRR({-100,230,-132},0.19)', .2, 1e-10],
    ['MIRR({1,2,3},0.2,0.5)', '#DIV/0!'], ['NPV(-1,1,2)', '#DIV/0!'],
    ["NPV(0.1,'Cash inputs'!A6:E6)", -400 / 11 + 700 / 1.21],
    ["FVSCHEDULE(100,'Cash inputs'!A8:D8)", 93.5], ["FVSCHEDULE(100,'Cash inputs'!A9:C9)", '#VALUE!'],
    ["XIRR('Cash inputs'!A3:E3,'Cash inputs'!A2:D2)", '#NUM!'],
    ['XIRR({-100,110},{43000,42900})', '#NUM!'], ['XIRR({-100,110},{43000,43000})', '#NUM!'],
    ['XIRR({-100,110},{43000,43365})', .1, 1e-10], ['XNPV(0.1,{-100,110},{43000.95,43365.15})', 0, 1e-10],
    ['EFFECT(0.05,0)', '#NUM!'], ['DOLLARDE(1.02,0)', '#DIV/0!'], ['DOLLARFR(-1.125,16)', -1.02],
    ['PDURATION(0.1,10,12.1)', 2], ['RRI(2,10,12.1)', .1],
    ["PMT(0,4,'Cash inputs'!G2)", -250],
  ]],
];

const assets = [
  ['V108', [186083.33, 259639.42, 176814.44, 120410.64, 81999.64, 55841.76, 15845.10]
    .map((value, index) => [`DB(1000000,100000,6,${index + 1},7)`, value, money])],
  ['V111', [['DDB(2400,300,10*365,1)', 1.32, money], ['DDB(2400,300,10*12,1,2)', 40, money],
    ['DDB(2400,300,10,1,2)', 480, money], ['DDB(2400,300,10,2,1.5)', 306, money], ['DDB(2400,300,10,10)', 22.12, money]]],
  ['V321', [['SLN(30000,7500,10)', 2250.00]]],
  ['V342', [['SYD(30000,7500,10,1)', 4090.91, money], ['SYD(30000,7500,10,10)', 409.09, money]]],
  ['V370', [['VDB(2400,300,10*365,0,1)', 1.32, money], ['VDB(2400,300,10*12,0,1)', 40, money], ['VDB(2400,300,10*12,6,18)', 396.31, money]]],
  ['Asset limits', [
    ['SLN(100,20,0)', '#DIV/0!'], ['SYD(100,20,5,0)', '#NUM!'], ['DB(100,20,5,1,13)', '#NUM!'],
    ['DDB(100,20,5,1,0)', '#NUM!'], ['DDB(100,20,5,7)', '#NUM!'], ['VDB(120,0,5,0,0.5)', 24],
    ['VDB(120,0,5,4,5)', 12.96], ['VDB(120,0,5,4,5,2,TRUE)', 6.2208],
    ['VDB(120,0,5,1.5,1.5)', 0], ['VDB(120,0,5,4,6)', '#NUM!'],
  ]],
];

const couponPair = 'DATE(2007,1,25),DATE(2008,11,15),2';
const durationPair = 'DATE(2008,1,1),DATE(2016,1,1),0.08,0.09,2,1';
const bonds = [
  ['V085', [[`COUPDAYBS(${couponPair},1)`, 71], [`COUPDAYBS(${couponPair})`, 70]]],
  ['V086', [[`COUPDAYS(${couponPair},1)`, 181], [`COUPDAYS(${couponPair})`, 180]]],
  ['V087', [[`COUPDAYSNC(${couponPair},1)`, 110], [`COUPDAYSNC(${couponPair})`, 110]]],
  ['V088', [[`COUPNCD(${couponPair},1)`, 39217, undefined, 'date']]],
  ['V089', [[`COUPNUM(${couponPair},1)`, 4]]],
  ['V090', [[`COUPPCD(${couponPair},1)`, 39036, undefined, 'date']]],
  ['V129', [[`DURATION(${durationPair})`, 5.993774956, 5e-10]]],
  ['V236', [[`MDURATION(${durationPair})`, 5.7357, 5e-5]]],
  ['Coupon limits', [
    [`COUPDAYS(${couponPair},2)`, 180], [`COUPDAYS(${couponPair},3)`, 182.5], [`COUPDAYS(${couponPair},4)`, 180],
    [`COUPDAYBS(${couponPair},2)`, 71], [`COUPDAYSNC(${couponPair},3)`, 110],
    ['COUPPCD(DATE(2024,5,8),DATE(2026,8,31),2,1)-DATE(2024,2,29)', 0],
    ['COUPNCD(DATE(2024,5,8),DATE(2026,8,31),2,1)-DATE(2024,8,31)', 0],
    ['COUPDAYBS(DATE(2024,2,29),DATE(2026,8,31),2,1)', 0], ['COUPNUM(DATE(2024,2,29),DATE(2026,8,31),2,1)', 5],
    ['COUPNUM(DATE(2024,5,8),DATE(2026,8,31),3)', '#NUM!'], ['COUPDAYS(44121,44121,2)', '#NUM!'],
    ['DURATION(DATE(2024,1,1),DATE(2029,1,1),0,0.5,2,1)', 5], ['MDURATION(DATE(2024,1,1),DATE(2029,1,1),0,0.5,2,1)', 4],
  ]],
];

export const xlsxFinanceSheets = [['Cash and rates', cash], ['Asset depreciation', assets], ['Coupon dates', bonds]];

export function financeRows(groups) {
  let next = 5;
  return groups.map(([id, cases]) => [id, cases.map(([formula, expected, tolerance, display]) => ({ row: next++, formula, expected, tolerance, display }))]);
}
