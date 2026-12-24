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
import { documentCheck, installed } from '../document-check.mjs';
import assert from 'node:assert/strict';
import { test } from 'node:test';
import {unzipSync,zipSync} from 'fflate';
import { readFileSync,readdirSync } from 'node:fs';
import { join } from 'node:path';
import { createXlsxDocumentSession as open } from '../xlsx-session.mjs';

const checkFiles = documentCheck('xlsx', 'command-matrix');
const { createBlankXlsx } = await installed('growth.document.xlsx/dist/blank.js');
const root=checkFiles.fixtures;
const sample=n=>readFileSync(join(root,readdirSync(root).find(name=>name.startsWith('xlsx-'+n+'-')&&name.endsWith('.xlsx'))));
const sheetId='workbook:sheet:1',guid='{CD802259-B1C4-4B60-936C-8598F8D93ABC}';
const grid={kind:'sheet.setRange',sheet:sheetId,startCell:'A1',values:[['Label','Value'],['B',3],['D',4],['A',7]]};
const createView={kind:'workbook.upsertCustomView',name:'Sales',guid,activeSheet:0};
const registry={kind:'workbook.setSmartTagRegistry',registry:{types:[{namespaceUri:'urn:local:sales',name:'Region'}]}};
const addTable={kind:'sheet.manageStructuredTable',sheetId,action:'create',range:'A1:B4',header:true,name:'Sales'};
const shared={kind:'sheet.setSharedString',sheetId,cell:'A1',item:{kind:'plain',text:'old'}};
const s=(name,properties={})=>({kind:'sheet.'+name,sheetId,...properties});
const b=(name,properties={})=>({kind:'workbook.'+name,...properties});
const sheet=a=>a.worksheets.get(sheetId);
function unusedCache(){
  const parts=unzipSync(sample('61'));
  for(const path of Object.keys(parts)) if(path.startsWith('xl/pivotTables/') || path.includes('worksheets/_rels/')) delete parts[path];
  parts['[Content_Types].xml']=Buffer.from(Buffer.from(parts['[Content_Types].xml']).toString().replace(/<Override [^>]*pivotTables[^>]*\/>/gu,''));
  return Buffer.from(zipSync(parts));
}
const cases=[
  [{kind:'document.setConformance',conformance:'transitional'},[],'110'],
  [a=>s('filterPivotField',{sheetId:'workbook:sheet:2',pivotId:a.workbook.advancedData.pivotTables[0].id,
    filters:[{field:0,items:[0]}]}),[],'117'],
  [a=>s('setPivotGroupCollapsed',{sheetId:'workbook:sheet:3',pivotId:a.workbook.advancedData.pivotTables[0].id,
    rowIndex:0,collapsed:true}),[],'61'],
  [b('setProperties',{codeName:'LocalBook'})],
  [b('setView',{viewId:'workbook:view:0',showSheetTabs:false})],
  [b('setThemeColors',{colors:{accent1:'0066CC'}})],
  [b('setWebPublishing',{allowPng:true,dpi:144})],
  [b('deleteCustomView',{guid}),[createView]],
  [s('setCustomViews',{views:[{guid,showGridLines:false}]}),[createView]],
  [s('setSmartTags',{cells:[{reference:'A1',tags:[{typeIndex:0}]}]}),[registry]],
  [s('setProperties',{codeName:'LocalGrid'})],
  [s('setFormatProperties',{defaultRowHeight:21,customHeight:true})],
  [s('setCellWatches',{watches:[{reference:'A1'}]})],
  [s('setIgnoredErrors',{errors:[{ranges:['A1:A3'],numberStoredAsText:true}]})],
  [s('setScenarios',{scenarios:{items:[{name:'Plan',inputs:[{reference:'B2',value:'8'}]}]}})],
  [s('setCustomProperties',{properties:[{name:'Region',contentType:'application/octet-stream',dataBase64:'YWJj'}]})],
  [s('setWebPublishItems',{items:[{id:1,divId:'report',sourceType:'range',sourceReference:'A1:B4',destinationFile:'report.html'}]})],
  [s('setPhoneticProperties',{properties:{fontId:0,type:'Hiragana'}}),[],'05'],
  [s('setSortState',{sortState:{reference:'A1:B4',conditions:[{reference:'B2:B4',descending:true}]}}),[grid]],
  [s('setAutoFilter',{filter:{reference:'A1:B4',columns:[]}}),[grid]],
  [s('filterRange',{range:'A1:B4',column:1,acceptedValues:['A'],hasHeader:true}),[grid]],
  [s('setSparklineGroup',{sparklines:[{dataFormula:'Sheet1!B2:B4',targetCell:'C2'}]}),[grid]],
  [s('setCommentLayout',{cell:'A1',visible:true}),[s('setComment',{cell:'A1',author:'Local',text:{kind:'plain',text:'Sales'}})]],
  [s('moveRows',{startRow:2,count:1,before:5}),[grid]],
  [s('moveColumns',{startColumn:1,count:1,before:3}),[grid]],
  [s('moveCell',{sourceSheetId:sheetId,sourceCell:'B2',destinationSheetId:sheetId,destinationCell:'E4'}),[grid]],
  [a=>s('updateTable',{tableId:sheet(a).tables[0].id,name:'LocalSales'}),[grid,addTable]],
  [b('compactSharedStrings'),[shared,{...shared,item:{kind:'plain',text:'new'}}]],
  [b('deleteCalculationChain'),[b('rebuildCalculationChain')],'05'],
  [b('setConnection',{connectionId:19,background:false}),[],'70'],
  [b('disableExternalRefresh'),[],'70'],
  [b('removeConnection',{connectionId:11}),[],'110'],
  [b('removeExternalReference',{externalReferenceId:'workbook:external-reference:2'}),[],'70'],
  [b('setPivotCache',{cacheId:901,refreshOnLoad:true}),[],'61'],
  [b('removePivotCache',{cacheId:901}),[],'unused'],
  [a=>s('copyChart',{drawingId:sheet(a).drawings[0].id,sourceSheetId:sheetId,anchor:sheet(a).drawings[0].anchor}),[],'07'],
  [a=>s('setDrawingRotation',{drawingId:sheet(a).drawings[0].id,rotation:33}),[],'97'],
  [a=>s('setDrawingCrop',{drawingId:sheet(a).drawings[0].id,crop:{left:0.1,top:0,right:0,bottom:0}}),[],'97'],
];
for (const [given,setup=[],n] of cases) {
  const name=given.kind??given.toString().split("'")[1];
  test('K142 '+name+' commits, compiles, reopens and rolls back',()=>{
    const input=n==='unused'?unusedCache():n?sample(n):Buffer.from(createBlankXlsx());
    const book=open('matrix.xlsx',input);
    for (const command of setup) book.apply(command);
    const change=typeof given==='function'?given(book.ast()):given;
    const before=book.ast();
    const result=book.apply(change);
    assert.equal(result.changed,true,change.kind);
    const {bytes,report}=book.compile();
    if(change.kind==='workbook.deleteCustomView') {
      assert.equal(book.ast().workbook.customWorkbookViews.length,0);
      assert.ok(!report.changed.length || report.changed.includes('xl/workbook.xml'));
    } else assert.ok(report.changed.length,change.kind);
    assert.deepEqual(report.unplanned,[]);
    const reopened=open('matrix.xlsx',bytes);
    assert.equal(reopened.ast().parseDiagnostics.length,0,change.kind);
    assert.equal(reopened.ast().workbook.conformance,book.ast().workbook.conformance);
    assert.equal(book.undo(),true);
    assert.equal(book.ast(),before);
    assert.equal(book.redo(),true);
    assert.deepEqual(book.compile().bytes,bytes);
    book.close();reopened.close();
  });
}
