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
import assert from 'node:assert/strict';
import {test} from 'node:test';
import { createEmptyXlsxDocumentSession, createXlsxDocumentSession } from '../xlsx-session.mjs';

test('U-P21/U-P22 visible extrema and counts use the same AST cells in every window',()=>{
  const book=createEmptyXlsxDocumentSession(),sheet='workbook:sheet:1';
  const set=(cell,value)=>({kind:'sheet.setCell',sheet,cell,value});
  book.apply({kind:'document.batch',commands:[set('A1',-7.25),set('A2',1200),set('B2',-2300),set('A3','010'),
    set('A4',2.125),set('A5',0),set('B7',-99),{kind:'sheet.setRowProperties',sheetId:sheet,row:2,hidden:true},
    {kind:'sheet.setColumnProperties',sheetId:sheet,min:2,max:2,hidden:true}]});
  const saved=book.serialize();
  for(const s of [book,createXlsxDocumentSession('status.xlsx',saved),createXlsxDocumentSession('status.xlsx',saved,{preview:false,paged:true})]){
    for(const visibleOnly of [true,false]){
      const request={view:'selection-summary',sheet,ranges:['A1:B7','A3:A4'],visibleOnly};
      assert.ok(!('minimum' in s.readWorkbookView(request)));
      const whole=s.readWorkbookView({...request,extrema:true});
      const expected=visibleOnly?[-7.25,2.125,4,3]:[-2300,1200,7,6];
      assert.deepEqual([whole.minimum,whole.maximum,whole.count,whole.numeric],expected);
      const min=[],max=[];
      let page,n=0;
      do{
        page=s.readWorkbookView({...request,extrema:true,windowed:true,windowRows:1,nextRow:page?.nextRow,expected:page?.expected});
        if(page.numeric){min.push(page.minimum);max.push(page.maximum)}
        else assert.ok(!('minimum' in page)&&!('maximum' in page));
        n+=page.count;
      }while(page.nextRow);
      assert.deepEqual([Math.min(...min),Math.max(...max),n],expected.slice(0,3));
    }
  }
});
