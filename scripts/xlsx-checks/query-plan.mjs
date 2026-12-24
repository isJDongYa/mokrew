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
import { installed } from '../document-check.mjs';
import assert from 'node:assert/strict';
import {test} from 'node:test';

const { queryPivot,transformQuery } = await installed('growth.document.xlsx/dist/ui/sheet-query-plan.js');

const stations=[['Valve','Flow','Stage'],['Oak',10,'Morning'],['Cedar',20,'Afternoon'],
  ['Pine',30,'Morning'],['Maple',40,'Evening'],['Spare',55,'Afternoon']];
const replay=(steps,matrix=stations)=>transformQuery(matrix,JSON.parse(JSON.stringify(steps)));

test('Query PivotTable output uses the transformed schema and native field constraints',()=>{
  const renamed=replay([{kind:'rename',column:'Flow',name:'Volume'}]);
  assert.deepEqual(queryPivot(renamed),{row:'Valve',value:'Volume',op:'sum'});
  assert.deepEqual(queryPivot([['Qty','Name'],[0,'North']]),{row:'Name',value:'Qty',op:'sum'});
  assert.deepEqual(queryPivot([['Id','Name'],['003','North']]),{row:'Id',value:'Name',op:'count'});
  const selected={row:'Stage',column:'Valve',value:'Volume',op:'sum'};
  for(const op of ['sum','count','countNums','average','min','max']){
    const fields={...selected,op};
    assert.deepEqual(queryPivot(renamed,fields),fields);
  }
  for(const bad of [{row:'Valve'},{column:'Volume'},{value:'Stage'},{value:'Flow'},{op:'median'}])
    assert.throws(()=>queryPivot(renamed,{...selected,...bad}));
  for(const matrix of [[['A','B']],[['A'],[1]],[['X'.repeat(256),'B'],['a',0]],
    [['A','B'],...Array(25000).fill(['North',1])]])assert.throws(()=>queryPivot(matrix));
  assert.equal(renamed[1][1],10);
});

test('A query preview is detached and serializable. Replay matches names even after the source columns move',()=>{
  const steps=[
    {kind:'type',column:'Flow',type:'integer'},
    {kind:'filter',column:'Flow',test:'above',value:'20'},
    {kind:'sort',column:'Flow',descending:true},
    {kind:'rename',column:'Valve',name:'Station'},
    {kind:'keep',columns:['Station','Flow']},
  ];
  const out=replay(steps);
  assert.deepEqual(out,[['Station','Flow'],['Spare',55],['Maple',40],['Pine',30]]);
  const changed=[['Flow','Stage','Valve'],['215','Afternoon','Cedar'],['30','Morning','Pine']];
  assert.deepEqual(replay(steps,changed),[['Station','Flow'],['Cedar',215],['Pine',30]]);
  assert.equal(changed[1][0],'215');
  assert.equal(stations[0][0],'Valve');
  const copy=replay([]);
  copy[1][1]=99;
  assert.equal(stations[1][1],10);
  assert.throws(()=>replay(steps,[['Valve','Flux'],['A',1]]),/步骤 1.*Flow/u);
});

test('Invalid cells, duplicate headers and malformed or stale steps fail before writing',()=>{
  for(const m of [[],[[]],[['A','a']],[[null]],[[1]],[['A'],['x','y']],[['A'],[NaN]],[['A'],[{}]],[['A'],[undefined]]])
    assert.throws(()=>replay([],m));
  for(const step of [
    {kind:'rename',column:'Valve',name:'FLOW'},
    {kind:'rename',name:'MissingColumn'},
    {kind:'sort',column:'Flow',descending:'false'},
    {kind:'format',column:'Stage',style:'missing'},
    {kind:'fill',column:'Flow',direction:'left'},
    {kind:'condition',column:'Stage',equals:'0',name:'Flag'},
    {kind:'remove',columns:stations[0]},
    {kind:'keep',columns:['Flow','Flow']},
    {kind:'rows',action:'keepTop',count:-2},
    {kind:'type',column:'Stage',type:'number'},
    {kind:'merge',columns:['Flow'],name:'test',delimiter:','},
    {kind:'split',column:'Valve',delimiter:''},
    {kind:'unknown'}
  ])assert.throws(()=>replay([step]),/步骤 1/u);
  const renamed={kind:'rename',column:'Valve',name:'Station'};
  const move={kind:'move',column:'Station',to:'last'};
  assert.deepEqual(replay([renamed,move])[0],['Flow','Stage','Station']);
  assert.throws(()=>replay([move]),/Station/u);
});

test('Field types retain false, zero, leading zero text, null and valid leap days',()=>{
  const source=[['Key','Flow','Ok','Date'],['0002','0','否','2024-02-29'],['0003','-1.25e2','TRUE',null]];
  const typed=['text','number','boolean','date'].map((type,i)=>({kind:'type',type,column:source[0][i]}));
  assert.deepEqual(replay(typed,source),[source[0],['0002',0,false,'2024-02-29'],['0003',-125,true,null]]);
  for(const [value,type] of [['0x10','number'],['1e999','number'],['3.5','integer'],['2025-02-29','date'],['maybe','boolean']])
    assert.throws(()=>replay([{kind:'type',column:'A',type}],[['A'],[value]]),/第 2 行/u);
});

test('Fill, trim, filter and dedup preserve stable order and typed keys',()=>{
  const data=[['K','V'],[' A ',false],['A',null],['B',0],['C',''],[null,null]];
  assert.deepEqual(replay([{kind:'nonempty'},{kind:'fill',column:'V',direction:'down'},
    {kind:'format',column:'K',style:'trim'},{kind:'unique',columns:['K']}],data),
    [data[0],['A',false],['B',0],['C',0]]);
  assert.equal(replay([{kind:'fill',column:'V',direction:'up'}],data)[2][1],0);
  const keys=[['K'],[1],['1'],[false],['false'],[null],['']];
  assert.deepEqual(replay([{kind:'unique',columns:['K']}],keys),keys);
  assert.deepEqual(replay([{kind:'rows',action:'keepBottom',count:0}]),[stations[0]]);
  assert.deepEqual(replay([{kind:'rows',action:'removeBottom',count:0}]),stations);
});

test('Native transformation steps produce predictable arithmetic, text and aggregation results',()=>{
  const steps=[{kind:'copy',column:'Flow',name:'Old'},{kind:'replace',column:'Flow',find:'20',replacement:'215'},
    {kind:'calculate',column:'Flow',other:'Old',op:'-',name:'Delta'},
    {kind:'condition',column:'Delta',equals:'0',yes:'same',no:'new',name:'Flag'}];
  assert.deepEqual(replay(steps)[2],['Cedar',215,'Afternoon',20,195,'new']);
  const group={kind:'group',by:'Stage',column:'Flow',op:'sum',name:'Total'};
  assert.deepEqual(replay([...steps,group]),[['Stage','Total'],['Morning',40],['Afternoon',270],['Evening',40]]);
  assert.throws(()=>replay([{kind:'calculate',column:'V',other:'V',op:'/',name:'Ratio'}],[['V'],[0]]),/零/u);
  assert.deepEqual(replay([{kind:'merge',columns:['Valve','Stage'],name:'Id',delimiter:'|'},
    {kind:'split',column:'Id',delimiter:'|'}])[2],[20,'Cedar','Afternoon']);
  assert.deepEqual(replay([{kind:'demote'},{kind:'promote'}]),stations);
});

test('Pivot, unpivot and transpose preserve coordinates and reject ambiguous repeated values',()=>{
  const data=[['Key','A','B'],['One',2,null],['Two',0,4]];
  const unpivot={kind:'unpivot',columns:['A','B'],attribute:'Metric',value:'Reading'};
  const pivot={kind:'pivot',column:'Metric',value:'Reading'};
  assert.deepEqual(replay([unpivot,pivot],data),data);
  assert.throws(()=>replay([unpivot,pivot],[...data,data[1]]),/重复/u);
  assert.deepEqual(replay([{kind:'transpose'}],data),[['Column1','Column2'],['One','Two'],[2,0],[null,4]]);
});

test('A sparse pivot fails before allocating more cells than the local query supports',()=>{
  const rows=[['Key','Field','Value'],...Array.from({length:1000},(_,i)=>[i,'n'+i,i])];
  assert.throws(()=>replay([{kind:'pivot',column:'Field',value:'Value'}],rows),/50,000/u);
  assert.equal(rows.length,1001);
});

const { gridValue } = await installed('growth.document.xlsx/dist/ui/sheet-local-panels.js');
const { checkedQuery,folderRows,parseQuerySource,sourceRows,textMatrix } = await installed('growth.document.xlsx/dist/ui/sheet-query-source.js');

const source={version:1,kind:'workbook',name:'input.xlsx',sheet:'Stations',header:2,
  columns:[0,1,2],steps:[],encoding:'auto',delimiter:'auto'};
const parse=options=>parseQuerySource(JSON.stringify({...source,...options}));

test('Local import reads shared text rather than its SST index and keeps numeric and boolean cells typed',()=>{
  const input=[['title'],['Valve','Flow','Stage'].map((value,i)=>gridValue({textKind:'text',value,rawValue:String(i+1)})),
    [gridValue({textKind:'text',value:'001',rawValue:'6'}),gridValue({textKind:'number',value:'10.00',rawValue:'10'}),
      gridValue({textKind:'boolean',value:'FALSE',rawValue:'0'})]];
  assert.deepEqual(checkedQuery(sourceRows(input,parse()),[]),[stations[0],['001',10,false]]);
  assert.deepEqual(sourceRows(input,parse({columns:[2,0]})),[['Stage','Valve'],[false,'001']]);
  assert.throws(()=>sourceRows(input,parse({columns:[3]})),/所选列/);
});

test('Query source bounds and projections survive JSON round trips and reject invalid selections',()=>{
  assert.deepEqual(parse(),source);
  for(const invalid of [{name:'../book.xlsx'},{header:0},{header:1.5},{columns:[]},{columns:[2,2]},
    {columns:[16384]},{encoding:'other'},{delimiter:'ab'},{steps:Array(257).fill({})},
    {kind:'range',range:'Other!A1:C4'},{kind:'folder',files:[{file:'../book.csv',sheet:'1'}]},
    {kind:'folder',files:[]},{kind:'folder',files:new Array(33).fill({file:'book.csv',sheet:'1'})}])
    assert.throws(()=>parse(invalid));
  assert.throws(()=>checkedQuery([stations[0]],[]));
});

test('Folder import handles quoted delimiters and reordered fields while retaining file names, zero and leading zeros',async()=>{
  const csv={east:'Key,Name,Qty\r\n001,Pier,3',west:'Qty,Key,Name\n0,002,"Bay, West"',bad:'Field,Name,Qty\n700,Reef,1'};
  const files=Object.keys(csv).map(sheet=>({file:sheet+'.csv',sheet}));
  const options={kind:'folder',header:1,files};
  const read=async(file,sheet)=>textMatrix(btoa(csv[sheet]),file,'auto','auto');
  await assert.rejects(()=>folderRows(parse(options),read),/bad.csv/);
  assert.deepEqual(await folderRows(parse({...options,skipErrors:true}),read),
    [['源名称','Key','Name','Qty'],['east.csv','001','Pier',3],['west.csv','002','Bay, West',0]]);
  await assert.rejects(()=>folderRows(parse({...options,skipErrors:true}),async()=>{throw new RangeError('too large')}),/too large/);
  assert.deepEqual(await folderRows(parse({...options,listFiles:true}),read),
    [['名称','扩展名'],['east.csv','csv'],['west.csv','csv'],['bad.csv','csv']]);
});

const { connectionRows,connectionMatrix } = await installed('growth.document.xlsx/dist/ui/sheet-query-source.js');
const textSetup={quote:'"',collapse:false,delimiters:[','],fixed:false,breaks:[],trailingMinus:true,types:[]};
test('A text connection replays its start row, fixed-width positions and typed columns',()=>{
  const lines='Ignore\nID   Datestamp  Qty   Skip\n001  2026-01-01 34-   x\n002  2026-01-02 0     y';
  const fixed={...textSetup,fixed:true,breaks:[5,16,22],types:['text','year-month-day','auto','skip']};
  const cells=connectionMatrix(connectionRows(lines,fixed,2),fixed);
  assert.deepEqual(cells,[['ID','Datestamp','Qty'],['001',46023,-34],['002',46024,0]]);
  const spec=parse({name:'fixed.txt',kind:'text',textOptions:fixed});
  assert.deepEqual(spec.textOptions,fixed);
  assert.throws(()=>connectionRows(lines,{...fixed,breaks:[2,1]},1));
  assert.throws(()=>connectionRows(lines,{...fixed,breaks:[9999999]},1));
  assert.throws(()=>connectionRows(lines,{...fixed,fixed:false,delimiters:['"']},1));
  assert.throws(()=>connectionRows(lines,fixed,0));
  assert.throws(()=>parse({kind:'range',range:'A1:C8',textOptions:fixed}));
});
test('Multiple separators, consecutive delimiters and quotes preserve the logical fields',()=>{
  const setup={...textSetup,delimiters:[',',';','\t'],collapse:true};
  const raw='ID,Name,Notes\n001,;"Bay, West"\t"one; two"\n002,;"Line\nTwo"\t"He said ""yes"""';
  const rows=connectionRows(raw,setup,1);
  assert.deepEqual(rows,[['ID','Name','Notes'],['001','Bay, West','one; two'],['002','Line\nTwo','He said "yes"']]);
  assert.throws(()=>connectionMatrix(rows,{...setup,types:['skip','skip','skip']}));
  assert.throws(()=>connectionRows('Name,Value\n"test',setup,1));
});
test('Directory sample output uses the selected file with text quantities without changing the numeric merged query',async()=>{
  const single={...source,kind:'folder',header:1,name:'Readings',files:[{file:'west.csv',sheet:'west'}],sample:true};
  const load=async plain=>textMatrix(btoa('Key,Name,Qty\n001,"Bay, West",10'),'west.csv','auto','auto',plain);
  assert.deepEqual(await folderRows(parse(single),()=>load(true)),[['Key','Name','Qty'],['001','Bay, West','10']]);
  assert.deepEqual(await folderRows(parse({...single,sample:undefined}),()=>load(false)),
    [['源名称','Key','Name','Qty'],['west.csv','001','Bay, West',10]]);
  assert.throws(()=>parse({...single,files:[...single.files,...single.files]}));
});
