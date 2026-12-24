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
import { documentCheck, tree as installationRoot } from '../document-check.mjs';
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import { readFileSync as read, writeFileSync as write } from 'node:fs';
import {join,resolve} from 'node:path';
import {test} from 'node:test';
import { xlsxPart, createXlsxDocumentSession as open } from '../xlsx-session.mjs';

const checkFiles = documentCheck('xlsx', 'derived-consumers');
const { calculateXlsxModel } = await xlsxPart('spreadsheet/formulaCalculation.js');

const name='arch07-X417-73b932fb.xlsx';
const path=join(checkFiles.fixtures,name);
const input=read(path),out=checkFiles.output;
const sha=b=>createHash('sha256').update(b).digest('hex');
const build=sha(read(resolve(installationRoot, 'tree-lock.json')));
const a='workbook:sheet:1',b='workbook:sheet:2';
const set=(cell,value,sheet=a)=>({kind:'sheet.setCell',sheet,cell,value});
const formula=(cell,text,sheet=a)=>({...set(cell,null,sheet),formula:{kind:'normal',text}});
const batch=(s,...commands)=>s.apply({kind:'document.batch',commands});
const view=(s,cell,sheetId=a)=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',cell,sheetId}}).xlsx.cell;
const model=s=>s.ast().worksheets.get(a);

function exercise(tag,scenario){
  for(const preview of [true,false])test(tag+' · preview '+preview,()=>{
    const key=tag+(preview?'-visual':'-ast');
    const log={build,name,original:sha(input),preview,steps:[],outputs:[]};
    const s=open(name,input,{preview});
    const step=(label,state)=>log.steps.push({label,state,generation:s.state().generation});
    const save=(label,check)=>{
      for(const mode of ['incremental','full']){
        const file=key+'-'+label+'-'+mode+'.xlsx',p=join(out,file);
        write(p,s.compile({mode}).bytes);
        const raw=read(p),d=open(name,raw,{preview,calculateOnOpen:false});
        try{
          const result=check(d);
          d.apply(set('K4','next'));
          assert.ok(d.undo());assert.ok(d.redo());assert.equal(view(d,'K4').value,'next');
          log.outputs.push({file,digest:sha(raw),label,mode,result});
        }finally{d.close()}
      }
    };
    try{
      scenario(s,step,save);
      assert.equal(sha(read(path)),log.original);
      write(join(out,key+'.json'),JSON.stringify(log,null,2));
    }finally{s.close()}
  });
}
exercise('table',(s,step,save)=>{
  const table=s=>model(s).tables[0];
  const action=(action,rest)=>s.apply({kind:'sheet.manageStructuredTable',sheetId:a,...(action==='create'?{}:{tableId:table(s).id}),action,...rest});
  batch(s,set('B5','Category'),set('C5','Base'),set('B6','East'),set('C6',12),set('B7','West'),set('C7',16),set('D5','Double'));
  action('create',{range:'B5:C7',header:true,name:'Orders'});
  const cols=d=>table(d).columns.map(c=>c.name);
  step('created',cols(s));
  action('resize',{range:'B5:D7'});
  assert.deepEqual(cols(s),['Category','Base','Double']);step('wider',cols(s));
  assert.ok(s.undo());assert.deepEqual(cols(s),['Category','Base']);assert.ok(s.redo());
  action('column-formula',{column:2,formula:'=Orders[[#This Row],[Base]]*2'});
  action('totals',{show:true});action('total-function',{column:1,function:'sum'});
  batch(s,formula('H1','SUM(Orders[Base])'),formula('H2','Orders[[#Headers],[Base]]'),formula('H3','Orders[[#Totals],[Base]]'));
  const verify=(d,title,appended)=>{
    const total=appended?36:28,last=appended?9:8;
    const range='B5:D'+last;
    assert.equal(table(d).range,range);
    assert.deepEqual(cols(d),['Category',title,'Double']);
    const records=[];
    const root=d.ast(),graph=calculateXlsxModel(root.workbook,root.worksheets,root.sharedStrings,{snapshot:true});
    const record=(ref,value,formula)=>{
      const cell=view(d,ref);
      assert.equal(cell.value,value,ref);assert.equal(cell.formula.text,formula,ref);
      records.push({ref,value,formula,edges:graph.dependencies(a,ref)});
    };
    record('H1',total,'SUM(Orders['+title+'])');
    record('H2',title,'Orders[[#Headers],['+title+']]');
    record('H3',total,'Orders[[#Totals],['+title+']]');
    for(const [i,amount] of (appended?[12,16,8]:[12,16]).entries())record('D'+(i+6),amount*2,'Orders[[#This Row],['+title+']]*2');
    record('C'+last,total,'SUBTOTAL(109,Orders['+title+'])');
    record('D'+last,total*2,'SUBTOTAL(109,Orders[Double])');
    assert.equal(view(d,'A1').value,417);
    return {range,columns:cols(d),records};
  };
  step('base',verify(s,'Base',false));
  action('rename-column',{column:1,name:'Count'});step('rename',verify(s,'Count',false));
  assert.ok(s.undo());step('undo rename',verify(s,'Base',false));assert.ok(s.redo());
  save('renamed',d=>verify(d,'Count',false));
  s.apply({kind:'sheet.appendRecord',sheetId:a,range:'B5:D8',destination:'B8',values:['South','8']});
  step('append',verify(s,'Count',true));
  assert.ok(s.undo());step('undo append',verify(s,'Count',false));
  assert.ok(s.redo());step('redo append',verify(s,'Count',true));
  save('expanded',d=>verify(d,'Count',true));
});

exercise('chart',(s,step,save)=>{
  s.apply({kind:'workbook.addSheet',name:'Other'});
  batch(s,set('A1','Labels',b),set('B1','Amounts',b),...['A','B','C','D'].flatMap((v,i)=>[set('A'+(i+2),v,b),set('B'+(i+2),[2,8,4,6][i],b)]));
  const area=c=>"'Other'!$"+c+'$2:$'+c+'$5';
  s.apply({kind:'sheet.addChart',sheetId:a,chartType:'bar',legend:true,seriesNameFormula:"'Other'!$B$1",
    title:'Counts',name:'Reports',categoriesFormula:area('A'),valuesFormula:area('B'),
    anchor:{kind:'oneCell',from:{row:3,column:4},width:300,height:180}});
  const verify=(d,value,state)=>{
    const chart=model(d).drawings.find(v=>v.kind==='chart'),series=chart.chart.plots[0].series[0];
    const values=[value,8,4,6];
    assert.equal(d.ast().workbook.sheets.find(q=>q.id===b).state,state);
    assert.deepEqual(series.values,values);
    const object=d.readWorkbookView({view:'xlsx-agent-ast',selector:{sheetId:a,scope:'object',query:chart.id}}).xlsx;
    assert.deepEqual(object.items[0].values,values);
    if(d===s && d.ast().preview.workbook.sheets[0]?.drawings?.length){
      const point=d.preview().workbook.sheets.find(q=>q.id===a).drawings.find(v=>v.chart);
      assert.ok(point);
    }
    assert.equal(view(d,'A1').value,417);
    return {state,values,formula:series.valueFormula,chart:chart.chartPartPath};
  };
  step('base',verify(s,2,'visible'));
  save('visible',d=>verify(d,2,'visible'));
  s.apply({kind:'workbook.setSheetState',sheetId:b,state:'veryHidden'});
  step('hidden',verify(s,2,'veryHidden'));save('hidden',d=>verify(d,2,'veryHidden'));
  s.apply(set('B2',11,b));step('live',verify(s,11,'veryHidden'));
  assert.ok(s.undo());step('undo',verify(s,2,'veryHidden'));
  assert.ok(s.redo());step('redo',verify(s,11,'veryHidden'));
  save('new',d=>verify(d,11,'veryHidden'));
});
