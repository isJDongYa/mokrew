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
export const pivotFormulaFixtures = ['xlsx-58-pivot-report-formulas.xlsx'];
export const pivotFormulaCases = [
  [137, 'GETPIVOTDATA("Sales",Reports!$A$4)', 49325],
  [137, 'GETPIVOTDATA("Sum of Sales",Reports!$B$9)', 49325],
  [137, 'GETPIVOTDATA("Sales",SalesReport,"Month","March")', 30337],
  [137, 'GETPIVOTDATA("Sales",Reports!$A$4,"Month","March","Product","Produce","Salesperson","Buchanan")', 10201],
  [137, 'GETPIVOTDATA("SALES",Reports!$A$4,"Salesperson","BUCHANAN","month","march","Product","Produce")', 10201],
  [137, 'GETPIVOTDATA("Sales",Reports!$A$4,"Month","March","Product","Produce")', 20337],
  [137, 'GETPIVOTDATA("Sales",Reports!$A$4,"Region","North","Month","March")', 30337],
  [137, 'GETPIVOTDATA("Sales",Reports!$A$4,"Region","North")', 49325],
  [137, 'GETPIVOTDATA("Sales",Reports!$A$4,"Region","South")', '#REF!'],
  [137, 'GETPIVOTDATA("Sales",Reports!$A$4,"Month","February","Product","Produce")', '#REF!'],
  [137, 'GETPIVOTDATA("Sales",Reports!$A$4,"Product","Beverages","Salesperson","Davolio")', '#REF!'],
  [137, 'GETPIVOTDATA("Sales",Reports!$E$4,"Month","March","Product","Beverages")', 10000],
  [137, 'GETPIVOTDATA("Sales",Reports!$E$4,"Product","Produce")', 39325],
  [137, 'GETPIVOTDATA("Sales",Reports!$A$4:$E$4,"Product","Produce")', 39325],
  [137, 'GETPIVOTDATA("Sales",Reports!$A$4,"Product","Produce")', '#REF!'],
  [137, 'GETPIVOTDATA("Sales",Reports!$Z$28)', '#REF!'],
  [137, 'GETPIVOTDATA("Unknown",Reports!$A$4)', '#REF!'],
  [137, 'GETPIVOTDATA("Sales",Reports!$A$4,"Month")', '#VALUE!'],
  [137, 'GETPIVOTDATA(17,Reports!$A$4)', '#VALUE!'],
  [137, 'GETPIVOTDATA("Sales",Reports!$B$2,"Region","North")', 49325],
  [137, 'GETPIVOTDATA("Sales",Reports!$A$4,"Month","March","Month","February")', '#REF!'],
];
