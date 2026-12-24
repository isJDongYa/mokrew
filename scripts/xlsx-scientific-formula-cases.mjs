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
export const scientificFormulaFixtures = ['xlsx-43-scientific-and-finance-formulas.xlsx'];

// NIST DLMF Bessel definitions, ECMA-376 examples with high-precision values,
// and Microsoft’s matching last-coupon examples for the standard's published results.
export const scientificFormulaCases = [
  [7, 'AMORDEGRC(2400,DATE(2008,8,19),DATE(2008,12,31),300,1,0.15,1)', 776],
  [7, 'AMORDEGRC(2400,DATE(2008,8,19),DATE(2008,12,31),300,0,0.15,1)', 330],
  [7, 'AMORDEGRC(2400,DATE(2008,8,19),DATE(2008,12,31),300,30,0.15,1)', 0],
  [7, 'AMORDEGRC(2400,DATE(2008,8,19),DATE(2008,12,31),300,1,0.4,1)', '#NUM!'],
  [8, 'AMORLINC(2400,DATE(2008,8,19),DATE(2008,12,31),300,1,0.15,1)', 360],
  [8, 'AMORLINC(2400,DATE(2008,8,19),DATE(2008,12,31),300,0,0.15,1)', 360 * 134 / 365],
  [8, 'AMORLINC(2400,DATE(2008,8,19),DATE(2008,12,31),300,6,0.15,1)', 300 - 360 * 134 / 365],
  [8, 'AMORLINC(2400,DATE(2008,8,19),DATE(2008,12,31),300,7,0.15,1)', 0],
  [8, 'AMORLINC(2400,DATE(2008,8,19),DATE(2008,12,31),300,1,0.15,5)', '#NUM!'],
  [23, 'BESSELI(-5.6,0)', 46.737551292637272],
  [23, 'BESSELI(2.345,5)', .023137792256107263],
  [23, 'BESSELI(45,30)', 119678765703296.87],
  [23, 'BESSELI(2,-1)', '#NUM!'],
  [24, 'BESSELJ(-5.6,0)', .02697088468511436],
  [24, 'BESSELJ(2.345,5)', .014627861747899214],
  [24, 'BESSELJ(17,0)', -.16985425215118355],
  [24, 'BESSELJ(3,20)*1E15', 1.2275946737992986],
  [24, 'BESSELJ(50,80)*1E11', 2.8051557721833452],
  [24, 'BESSELJ(0,2)', 0],
  [25, 'BESSELK(2.345,5)', 3.904137191875102],
  [25, 'BESSELK(100,8)*1E45', 6.401570212971932],
  [25, 'BESSELK(0,1)', '#NUM!'],
  [26, 'BESSELY(2.345,5)', -4.989778875097249],
  [26, 'BESSELY(17,5)', .0645464650293378],
  [26, 'BESSELY(4,-2)', '#NUM!'],
  [48, 'CONVERT(10,"ozm","g")', 283.49523125],
  [48, 'CONVERT(1,"yd","mm")', 914.4],
  [48, 'CONVERT(1,"yd","cm")', 91.44],
  [48, 'CONVERT(1,"yd","km")', .0009144],
  [48, 'CONVERT(1,"mi","Nmi")', 1609.344 / 1852],
  [48, 'CONVERT(1,"day","sec")', 86400],
  [48, 'CONVERT(0,"K","C")', -273.15],
  [48, 'CONVERT(32,"F","C")', 0],
  [48, 'CONVERT(1,"AU_gal","l")', 4.54609],
  [48, 'CONVERT(1,"US_gal","US_pt")', 8],
  [48, 'CONVERT(1,"m","KG")', '#N/A'],
  [48, 'CONVERT(1,"kyd","m")', '#N/A'],
  [48, 'CONVERT(1,"m","g")', '#N/A'],
  [243, 'ODDLPRICE(DATE(2008,2,7),DATE(2008,6,15),DATE(2007,10,15),0.0375,0.0405,100,2,0)', 99.87828601472135],
  [243, 'ODDLPRICE(DATE(2008,11,11),DATE(2021,3,1),DATE(2008,10,15),0.0785,0.0625,100,2,1)', 110.8745242841996],
  [243, 'ODDLPRICE(DATE(2008,2,7),DATE(2008,6,15),DATE(2008,3,1),0.0375,0.0405,100,2,0)', '#NUM!'],
  [244, 'ODDLYIELD(DATE(2008,4,20),DATE(2008,6,15),DATE(2007,12,24),0.0375,99.875,100,2,0)', .04519223562916885],
  [244, 'ODDLYIELD(DATE(2008,11,11),DATE(2021,3,1),DATE(2008,10,15),0.0575,84.5,100,2,0)', .08254808631495333],
  [244, 'ODDLYIELD(DATE(2008,4,20),DATE(2008,6,15),DATE(2007,12,24),0.0375,0,100,2,0)', '#NUM!'],
];
