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
import {blank,batch,set,formula,sheet,range,recalc} from './xlsx-function-roundtrip.mjs';

// Same source for AST tests and each independent desktop session.
export function fillFixture(){
  const s=blank('fill.xlsx',{preview:false});
  try {
    const style=(range,style,sheetId=sheet)=>({kind:'sheet.setRangeStyle',sheetId,range,style});
    const solid=rgb=>({fill:{pattern:'solid',foreground:{kind:'rgb',rgb}}});
    const target='workbook:sheet:2';
    batch(s,{kind:'workbook.addSheet',name:'Mirror'},{kind:'workbook.addSheet',name:'Other'},
     range('A1',[['Grid',10,20,30,40,50,60,70,80,90]]),range('A2',[['Formula',2],['Row 3',3],['Row 4',4],['Row 5',5]]),
     formula('C2','B2+$B$1+C$1'),formula('D2','C2*2'),formula('C5','B5+$B$1+C$1'),formula('D5','C5*2'),
     formula('G2','B2+G$1'),formula('G3','B3+G$1'),formula('J2','B2+J$1'),formula('J3','B3+J$1'),
     range('A7',[['Linear',2],['Growth',3],['Month',45322],['Weekday',45324],['Stop',4]]),range('A12',[['Trend',1,4,9]]),range('A13',[['Auto','Part01','Part03']]),range('A14',[['Second',10]]),
     set('H7',5),
     range('A16',[['Copy',112],['Contents',113],['Style',114]]),
     formula('C16','B16+$B$1'),formula('C17','B17+$B$1'),formula('C18','B18+$B$1'),
     style('B9:B10',{numberFormat:'yyyy-mm-dd'}),style('B16:C18',{...solid('FFFFCC80'),font:{bold:true},numberFormat:'0.00'}),
     style('C2:D2',solid('FFB3E5FC')),style('C5:D5',solid('FFCCFF90')),
     {...range('B16',[[51,52],[61,62],[71,72]]),sheet:target},
     {...set('B1',100),sheet:target},style('B16:C18',solid('FF80CBC4'),target));
    recalc(s);
    return s.compile({mode:'full'}).bytes;
  }finally{s.close()}
}
