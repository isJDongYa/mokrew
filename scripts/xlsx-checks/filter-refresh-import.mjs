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
import { documentCheck } from '../document-check.mjs';
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {resolve} from 'node:path';
import {test} from 'node:test';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
import { createXlsxDocumentSession as open } from '../xlsx-session.mjs';

const checkFiles = documentCheck('xlsx', 'filter-refresh-import');
// Derived entirely in memory from fixture 26. The source has no Mokrew
// visibility metadata, so the first edit must account for imported row flags.
const file='xlsx-26-metadata-merge-and-split.xlsx';
const source=unzipSync(readFileSync(resolve(checkFiles.fixtures,file)));
const page='xl/worksheets/sheet2.xml',sheetId='workbook:sheet:2';
const sheet=s=>s.ast().worksheets.get(sheetId);
const hidden=s=>sheet(s).rows.filter(row=>row.hidden).map(row=>row.index);
const filter=s=>sheet(s).autoFilter;
const criterion=s=>filter(s).columns[0].criteria;
const edit=(s,cell,value)=>s.apply({kind:'sheet.setCell',sheet:sheetId,cell,value});
const apply=(s,clear=false,filtered)=>s.apply({kind:'sheet.setAutoFilterColumn',sheetId,columnId:2,
  reference:filter(s).reference,...(clear?{criteria:null,clearFilteredRows:true,...(filtered?{importedRowVisibility:{manual:[],filtered}}:{})}:{criteria:{kind:'reapply',asOf:'2026-12-16'}})});

function imported(rule,{values=[10,20,30,40],flags=[],button='',format=''}={},run) {
  let xml=strFromU8(source[page]);
  for(const [i,value] of values.entries()){
    const r=5+i;
    const cell='<c r="C'+r+'" t="'+(typeof value==='number'?'n':'d')+'"><v>'+value+'</v></c>';
    if(r===10)xml=xml.replace('</sheetData>','<row r="10">'+cell+'</row></sheetData>');
    else xml=xml.replace(new RegExp('<c r="C'+r+'"[^>]*><v>[^<]*</v></c>'),cell);
    assert.ok(xml.includes(cell));
  }
  for(const r of flags)xml=xml.replace('<row r="'+r+'"','<row r="'+r+'" hidden="1"');
  xml=xml.replace('</sheetData>','</sheetData><autoFilter ref="A4:D'+(4+values.length)+'"><filterColumn colId="2"'+
    button+'>'+rule+'</filterColumn></autoFilter>').replace('</mergeCells>','</mergeCells>'+format);
  const bytes=zipSync({...source,[page]:strToU8(xml)},{mtime:new Date(2026,11,16)});
  const s=open(file,bytes,{preview:false});
  try{
    assert.deepEqual(hidden(s),flags);
    assert.ok(criterion(s));
    run(s);
  }finally{s.close()}
}

function round(s,check) {
  check(s);
  for(const mode of ['incremental','full']){
    const {bytes,report}=s.compile({mode});
    if(mode==='incremental')assert.deepEqual(report.unplanned,[]);
    const t=open(file,bytes,{preview:false});
    try{check(t)}finally{t.close()}
  }
}
function active(s,expected){
  assert.equal(sheet(s).properties.filterMode,true);
  assert.deepEqual(hidden(s),expected);
}
function cleared(s,expected){
  assert.deepEqual(hidden(s),expected);
  assert.ok(!sheet(s).properties.filterMode);
  assert.equal(filter(s).columns.length,0);
}

test('Top 1 compares ISO date cells to the same serial used as filterVal',()=>{
  const values=['01','02','03','04'].map(m=>'2026-'+m+'-01T00:00:00');
  imported('<top10 val="1"/>',{values},s=>{
    apply(s);
    round(s,t=>{active(t,[5,6,7]);assert.equal(criterion(t).filterValue,46113)});
  });
});
test('recomputing a missing lower date bound retains the row ownership fingerprint',()=>{
  imported('<dynamicFilter type="today" maxVal="3"/>',{values:[46371,46372,46372.75,46373]},s=>{
    apply(s);
    round(s,t=>{
      active(t,[5,8]);
      assert.deepEqual([criterion(t).value,criterion(t).maximumValue],[46372,46373]);
      assert.deepEqual([...sheet(t).filterVisibility.excluded],[5,8]);
    });
  });
});
for(const type of ['aboveAverage','belowAverage'])test(type+' excludes all six equal values',()=>{
  imported('<dynamicFilter type="'+type+'"/>',{values:Array(6).fill(1)},s=>{
    apply(s);
    round(s,t=>{active(t,[5,6,7,8,9,10]);assert.equal(criterion(t).value,1)});
  });
});

const custom='<customFilters><customFilter operator="lessThan" val="30"/></customFilters>';
const list='<filters><filter val="10"/><filter val="20"/></filters>';
test('reapplying an unchanged criterion persists filterMode and clearing removes explicit default buttons',()=>{
  imported(custom,{button:' hiddenButton="0" showButton="1"'},s=>{
    apply(s);
    round(s,t=>active(t,[7,8]));
    apply(s,true);
    round(s,t=>cleared(t,[]));
  });
});
for(const [kind,rule] of [['comparison',custom],['list',list]]){
  test(kind+' preserves an ambiguous hide through reapply until an explicit release',()=>{
    imported(rule,{flags:[7,8]},s=>{
      edit(s,'C7',10);
      apply(s);
      round(s,t=>active(t,[7,8]));
      apply(s,true);
      round(s,t=>cleared(t,[7,8]));
      assert.ok(s.undo());
      s.apply({kind:'sheet.setRowProperties',sheetId,row:7,hidden:false});
      apply(s,true,[8]);
      round(s,t=>cleared(t,[]));
    });
  });
  test(kind+' preserves an imported manual hide when an edit turns that row into a failed match',()=>{
    imported(rule,{flags:[5,7,8]},s=>{
      edit(s,'C5',44);
      round(s,t=>{
        assert.ok(sheet(t).filterVisibility.manual.has(5));
        assert.deepEqual(hidden(t),[5,7,8]);
      });
      apply(s,true,[7,8]);
      round(s,t=>cleared(t,[5]));
    });
  });
}

// C5:C7 have three different icons. C8 has no rule. Per P1 §18.3.2.9
// omitting iconId asks for cells without an icon.
for(const [label,id,stop,expected] of [
  ['middle icon',1,null,[5,7,8]],['no icon',null,null,[5,6,7]],
  ['false stopIfTrue',1,999,[5,7,8]],['true stopIfTrue',1,0,[5,6,7,8]]
])test('ordinary iconFilter with '+label,()=>{
  const prior=stop===null?'':'<cfRule type="cellIs" priority="1" operator="greaterThan" stopIfTrue="1"><formula>'+stop+'</formula></cfRule>';
  const format='<conditionalFormatting sqref="C5:C7">'+prior+'<cfRule type="iconSet" priority="2"><iconSet iconSet="3Arrows">'+
    '<cfvo type="num" val="0"/><cfvo type="num" val="15"/><cfvo type="num" val="25"/></iconSet></cfRule></conditionalFormatting>';
  imported('<iconFilter iconSet="3Arrows"'+(id===null?'':' iconId="'+id+'"')+'/>',{format},s=>{
    apply(s);
    round(s,t=>active(t,expected));
  });
});

test('native date comparison and relative date commands use the workbook date system and reject ambiguous dates',()=>{
  const values=['15','16','17','18'].map(day=>'2026-12-'+day+'T00:00:00');
  imported(custom,{values},s=>{
    const filterBy=criteria=>s.apply({kind:'sheet.setAutoFilterColumn',sheetId,columnId:2,reference:'A4:D8',criteria});
    filterBy({kind:'custom',and:true,conditions:[
      {operator:'greaterThanOrEqual',value:'46372'},{operator:'lessThan',value:'46374'}]});
    round(s,t=>active(t,[5,8]));
    for(const asOf of [undefined,'2026-02-29','16/12/2026'])assert.throws(()=>filterBy({kind:'dynamic',type:'today',asOf}));
    assert.deepEqual(hidden(s),[5,8]);
    filterBy({kind:'dynamic',type:'today',asOf:'2026-12-16'});
    round(s,t=>{
      active(t,[5,7,8]);
      assert.deepEqual([criterion(t).value,criterion(t).maximumValue],[46372,46373]);
    });
  });
});
