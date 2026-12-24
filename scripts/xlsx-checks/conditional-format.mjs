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
import { test } from 'node:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { createEmptyXlsxDocumentSession as blank, createXlsxDocumentSession as open } from '../xlsx-session.mjs';

const checkFiles = documentCheck('xlsx', 'conditional-format');
const bookName = 'conditional.xlsx', first = 'workbook:sheet:1';
const sheet = (s,id=first) => s.ast().worksheets.get(id);
const rules = (s,id) => sheet(s,id).conditionalFormattingRules;
const set = (cell,value,sheet=first) => ({kind:'sheet.setCell',sheet,cell,value});
const add = (type,ranges,priority,fields={}) => ({kind:'sheet.setConditionalFormattingRule',sheetId:first,type,ranges,priority,...fields});
const update = (rule,changes,sheetId=first) => ({...rule,kind:'sheet.setConditionalFormattingRule',sheetId,ruleId:rule.id,...changes});
const del = (rule,sheetId=first) => ({kind:'sheet.deleteConditionalFormattingRule',sheetId,ruleId:rule.id});
const query = (s,scope,options={},sheetId=first) => s.readWorkbookView({
  view:'xlsx-agent-ast',selector:{scope,sheetId,...options},
}).xlsx;
const details = (s,cell) => query(s,'details',{cell});
const applied = (s,cell) => details(s,cell).items.filter(item=>item.kind==='conditional');
const issues = (s,id=first) => query(s,'diagnostics',{limit:100},id).items.filter(i=>i.code==='XLSX_CF_RULE_TYPE_MISSING');
const grid = (s,row=1,column=1) => s.readWorkbookView({
  view:'grid',sheet:first,rowStart:row,rowCount:1,columnStart:column,columnCount:1,
}).rows[0].cells[0];
const paper = (s,cell) => s.readWorkbookView({view:'print',sheet:first,page:1}).cells.flatMap(r=>r.cells).find(item=>item.ref===cell);
const copy = (sourceCell,destinationCell) => ({kind:'sheet.copyCell',sourceSheetId:first,destinationSheetId:first,
  sourceCell,destinationCell,paste:'all'});
const batch = (s,...commands) => s.apply({kind:'document.batch',commands});
function unchanged(s,command,reason) {
  const before=s.ast(), state=s.state(), trail=s.auditTrail();
  assert.throws(()=>s.apply(command),reason);
  assert.equal(s.ast(),before);
  assert.deepEqual(s.state(),state);
  assert.deepEqual(s.auditTrail(),trail);
}

function roundtrip(s,preview,verify) {
  verify(s);
  for(const mode of ['incremental','full']) {
    const bytes=s.compile({mode}).bytes;
    const next=open(bookName,bytes,{preview});
    try { verify(next,unzipSync(bytes)); } finally { next.close(); }
  }
}

const rgb=hex=>({kind:'rgb',rgb:'FF'+hex});
const min={type:'min'},max={type:'max'};
const visual=(spec,priority,options={})=>add(spec.kind,['A1:A5'],priority,{visual:spec,...options});
const bar={kind:'dataBar',thresholds:[min,max],minLength:0,maxLength:100,showValue:false,color:rgb('336699')};
const tag=/<(?:\w+:)?cfRule\b[^>]*>/gu;
function withoutType(bytes,path) {
  const entries=unzipSync(bytes);
  const xml=strFromU8(entries[path]);
  const [firstRule]=xml.match(tag)??[];
  assert.ok(firstRule);
  const type=/\stype="(\w+)"/u.exec(firstRule)?.[1];
  assert.ok(type);
  entries[path]=strToU8(xml.replace(firstRule,firstRule.replace(' type="'+type+'"','')));
  return {bytes:Buffer.from(zipSync(entries)),type};
}

function verifyMissing(original,path,name) {
  const damaged=withoutType(original,path);
  const valid=open(name,original,{preview:false});
  try {
    const control=open(name,valid.compile({mode:'full'}).bytes,{preview:false});
    try {
      const model=[...control.ast().worksheets.values()].find(s=>s.partPath===path);
      assert.ok(model && !model.opaqueSource,name);
      assert.equal(rules(control,model.id).find(r=>!r.formattingIndex && !r.index).type,damaged.type);
      assert.equal(issues(control,model.id).length,0);
    } finally { control.close(); }
  } finally { valid.close(); }
  const session=open(name,damaged.bytes,{preview:false});
  try {
    const model=[...session.ast().worksheets.values()].find(s=>s.partPath===path);
    assert.ok(model && !model.opaqueSource,name);
    const list=rules(session,model.id);
    const missing=list.find(rule=>!rule.type);
    assert.ok(missing,name);
    const report=issues(session,model.id);
    assert.equal(report.length,1,name);
    assert.equal(report[0].partPath,path);
    assert.equal(report[0].sourceNodeId,missing.id);
    assert.equal(report[0].priority,missing.priority);
    assert.deepEqual(report[0].ranges,missing.ranges);
    assert.match(report[0].message,/cfRule\[1\]\/@type/u);
    assert.deepEqual(Buffer.from(session.serialize()),damaged.bytes);
    const untouched=open(name,session.compile({mode:'full'}).bytes,{preview:false});
    try {
      assert.equal(issues(untouched,model.id).length,1,name);
      assert.equal(rules(untouched,model.id).find(r=>!r.formattingIndex && !r.index).type,undefined);
    } finally {untouched.close();}
    unchanged(session,update(missing,{priority:2},model.id),/cfRule\[1\]\/@type/u);
    unchanged(session,{...add('expression',['A1'],1,{formulas:['1']}),sheetId:model.id},/cfRule\[1\]\/@type/u);
    session.apply(update(missing,{type:damaged.type,priority:1},model.id));
    assert.equal(issues(session,model.id).length,0);
    for (const mode of ['incremental','full']) {
      const bytes=session.compile({mode}).bytes;
      const result=strFromU8(unzipSync(bytes)[path]);
      const tags=result.match(tag);
      assert.ok(tags.every(item=>/\stype="\w+"/u.test(item)));
      const saved=open(name,bytes,{preview:false});
      try {
        assert.equal(issues(saved,model.id).length,0);
        const corrected=rules(saved,model.id).find(r=>r.id===missing.id);
        assert.equal(corrected.type,damaged.type);
        assert.equal(corrected.priority,1);
        assert.equal(rules(saved,model.id).length,list.length);
      } finally { saved.close(); }
    }
    return damaged.type;
  } finally { session.close(); }
}

const fixtures=checkFiles.fixtures;
test('C-050 original 14 missing-type reproducers are diagnosed, then repaired and reopened',()=>{
  const rows=[
    ['comparison-31-cold-chain-rule-priorities',1],['range-edited-31-cold-chain-rule-priorities',1],
    ['removed-31-cold-chain-rule-priorities',1],['unformatted-31-cold-chain-rule-priorities',2],
    ['xlsx-04-tables-validation-review',1],['xlsx-104-worksheet-copy-source',1],
    ['xlsx-112-native-relative-owners',3],['xlsx-120-native-chart-relocation',1],
    ['xlsx-31-cold-chain-rule-priorities',1],['xlsx-32b-classic-conditional-icons',1],
    ['xlsx-48-coating-register-styles',1],['xlsx-78-native-paste-all',1],
    ['xlsx-89-priority-sorting-and-filters',2],['xlsx-93-native-range-rules',1],
  ];
  const types=rows.map(([name,n])=>verifyMissing(readFileSync(resolve(fixtures,name+'.xlsx')),
    'xl/worksheets/sheet'+n+'.xml',name+'.xlsx'));
  assert.equal(types.filter(t=>t==='dataBar'||t==='iconSet').length,5);
});

for (const preview of [true,false]) {
  test('C-050 relative rules, overlapping ranges, DXF merge, stop, reorder and delete, preview='+preview,()=>{
    const s=blank(bookName,{preview});
    try {
      batch(s,set('A1',1),set('A2',2),set('A3',3),set('A4',4),set('B1',0),set('B2',3),set('B3',0),set('B4',5));
      s.apply(add('expression',['A1:A2','A4'],1,{formulas:['$B1>A1'],stopIfTrue:true,format:{fill:'#FFEEBB'}}));
      s.apply(add('cellIs',['A2:A4'],2,{operator:'greaterThan',formulas:['1'],format:{fill:'#AACCEE',bold:true}}));
      s.apply(add('expression',['A1:A4'],3,{formulas:['A1>0'],format:{color:'#448866'}}));
      const [stop,fill,font]=rules(s);
      const ids=(doc,cell)=>applied(doc,cell).map(i=>i.id);
      const check=doc=>{
        assert.deepEqual(ids(doc,'A1'),[font.id]);
        assert.deepEqual(ids(doc,'A2'),[stop.id]);
        assert.deepEqual(ids(doc,'A3'),[fill.id,font.id]);
        assert.deepEqual(ids(doc,'A4'),[stop.id]);
        assert.equal(details(doc,'A2').style.fill.background.rgb,'FFFFEEBB');
        assert.equal(details(doc,'A3').style.font.bold,true);
        assert.equal(details(doc,'A3').style.font.color.rgb,'FF448866');
        if (preview) {
          const cf=grid(doc,2).conditionalFormatting;
          assert.deepEqual(cf.ruleIds,[stop.id]);
          assert.deepEqual(cf.matchedRuleIds,[stop.id,fill.id,font.id]);
          assert.equal(cf.style.backgroundColor,'#FFEEBB');
          assert.equal(grid(doc,3).conditionalFormatting.style.color,'#448866');
          assert.deepEqual(paper(doc,'A2').conditionalFormatting,cf);
        }
      };
      roundtrip(s,preview,check);
      s.apply(set('B2',0));
      assert.deepEqual(ids(s,'A2'),[fill.id,font.id]);
      assert.ok(s.undo());
      s.apply(update(stop,{priority:2}));
      roundtrip(s,preview,doc=>{
        assert.deepEqual(rules(doc).map(r=>[r.priority,r.type]),[[1,'cellIs'],[2,'expression'],[3,'expression']]);
        assert.deepEqual(ids(doc,'A2'),[fill.id,stop.id]);
        assert.equal(details(doc,'A2').style.fill.background.rgb,'FFAACCEE');
        if (preview) assert.equal(grid(doc,2).conditionalFormatting.style.backgroundColor,'#AACCEE');
      });
      s.apply(del(stop));
      roundtrip(s,preview,doc=>{
        assert.deepEqual(ids(doc,'A2'),[fill.id,font.id]);
        assert.deepEqual(rules(doc).map(r=>r.priority),[1,2]);
      });
      s.apply(del(fill));s.apply(del(font));
      roundtrip(s,preview,doc=>{
        assert.deepEqual(ids(doc,'A2'),[]);
        if(preview)assert.equal(grid(doc,2).conditionalFormatting,undefined);
      });
      for(let i=0;i<4;i++)assert.ok(s.undo());
      check(s);
    } finally { s.close(); }
  });

  test('C-050 visual thresholds use the full AST range and report the same active visuals, preview='+preview,()=>{
    const s=blank(bookName,{preview});
    try {
      batch(s,set('A1',0),set('A2',25),set('A3',50),set('A4',100),set('A5','150'),set('B1',50));
      s.apply(visual(bar,1));
      s.apply(visual({kind:'colorScale',thresholds:[min,{type:'formula',value:'$B$1'},max],
        colors:[rgb('000000'),rgb('FF0000'),rgb('FFFF00')]},2));
      s.apply(visual({kind:'iconSet',thresholds:[min,{type:'num',value:'25',greaterThanOrEqual:false},{type:'percentile',value:'50'}],
        iconSet:'3Arrows',reverse:true,showValue:false},3));
      s.apply(add('expression',['A1:A5'],4,{formulas:['ISNUMBER(A1)'],format:{bold:true}}));
      const [barRule,scaleRule,iconRule,plain]=rules(s);
      const visuals=(doc,cell)=>applied(doc,cell).flatMap(i=>i.activeVisual?[i.activeVisual]:[]);
      const check=doc=>{
        const list=visuals(doc,'A2');
        assert.deepEqual(list.map(v=>v.kind),['dataBar','colorScale','iconSet']);
        assert.equal(list[0].percentage,25);
        assert.equal(list[0].showValue,false);
        assert.equal(list[1].color,'#800000');
        assert.equal(list[2].iconIndex,2);
        assert.equal(visuals(doc,'A3')[2].iconIndex,0);
        assert.deepEqual(visuals(doc,'A5'),[]);
        assert.equal(query(doc,'object',{query:scaleRule.id}).rule.visual.thresholds[1].value,'$B$1');
        if(preview) {
          assert.deepEqual(grid(doc,2).conditionalFormatting.visuals,list);
          assert.deepEqual(paper(doc,'A2').conditionalFormatting.visuals,list);
          assert.equal(grid(doc,5).conditionalFormatting,undefined);
        }
      };
      roundtrip(s,preview,check);
      s.apply(visual({...bar,color:rgb('003300')},5));
      roundtrip(s,preview,doc=>{
        assert.equal(applied(doc,'A2').length,5);
        assert.equal(visuals(doc,'A2').length,3);
        assert.equal(visuals(doc,'A2')[0].color,'#336699');
        if(preview)assert.deepEqual(grid(doc,2).conditionalFormatting.visuals,visuals(doc,'A2'));
      });
      assert.ok(s.undo());
      s.apply(set('B1',25));
      assert.equal(visuals(s,'A2')[1].color,'#FF0000');
      s.apply(set('A4',200));
      assert.equal(visuals(s,'A2')[0].percentage,12.5);
      if(preview)assert.deepEqual(grid(s,2).conditionalFormatting.visuals,visuals(s,'A2'));
      s.apply(update(barRule,{stopIfTrue:true}));
      roundtrip(s,preview,doc=>{
        assert.deepEqual(applied(doc,'A2').map(i=>i.id),[barRule.id]);
        if(preview) assert.deepEqual(grid(doc,2).conditionalFormatting.ruleIds,[barRule.id]);
      });
      s.apply(del(barRule));
      roundtrip(s,preview,doc=>{
        assert.deepEqual(applied(doc,'A2').map(i=>i.id),[scaleRule.id,iconRule.id,plain.id]);
        if(preview)assert.deepEqual(grid(doc,2).conditionalFormatting.visuals,visuals(doc,'A2'));
      });
    } finally { s.close(); }
  });

  test('C-050 unranked rules, numeric-only ranking and ties, preview='+preview,()=>{
    const s=blank(bookName,{preview});
    try {
      batch(s,...[10,30,30,20,'999',false,''].map((v,i)=>set('A'+(i+1),v)));
      for(const options of [{},{rank:0},{rank:1},{rank:25,percent:true,bottom:true}])
        s.apply(add('top10',['A1:A7'],rules(s).length+1,{...options,format:{bold:true}}));
      s.apply(add('aboveAverage',['A1:A7'],5,{format:{color:'#445566'}}));
      s.apply(add('expression',['A1:A7'],6,{rank:1,formulas:['FALSE()']}));
      roundtrip(s,preview,(doc,parts)=>{
        const all=rules(doc);
        assert.deepEqual(all.map(r=>r.rank),[undefined,0,1,25,undefined,1]);
        if(parts){
          const tags=strFromU8(parts['xl/worksheets/sheet1.xml']).match(tag);
          assert.equal(tags.length,6);
          assert.ok(tags.every(item=>/\stype="\w+"/u.test(item)));
          assert.doesNotMatch(tags[0],/ rank=/u);
          assert.match(tags[1],/ rank="0"/u);
        }
        for (const [i,want] of [[1,[4]],[2,[3,5]],[3,[3,5]],[4,[]],[5,[]],[6,[]],[7,[]]]) {
          assert.deepEqual(applied(doc,'A'+i).map(r=>r.priority),want,'A'+i);
          if(preview)assert.deepEqual(grid(doc,i).conditionalFormatting?.ruleIds??[],want.map(n=>all[n-1].id));
        }
      });
      for(const rank of [-1,1.1,4294967296])
        unchanged(s,add('top10',['A1'],1,{rank}),/rank/u);
      unchanged(s,add(undefined,['A1'],1,{rank:5}),/type/u);
    } finally { s.close(); }
  });
}

test('C-050 copying rules retains type, translated relative formulas and DXF identity',()=>{
  const s=blank(bookName);
  try {
    batch(s,set('A1',12),set('B1',13),set('E3',14));
    s.apply(add('expression',['A1'],1,{formulas:['B1>A1'],format:{color:'#ABCDEF'}}));
    s.apply(copy('A1','D3'));
    roundtrip(s,true,doc=>{
      const [source,target]=rules(doc);
      assert.equal(target.type,'expression');
      assert.notEqual(source.id,target.id);
      assert.equal(source.dxfId,target.dxfId);
      assert.deepEqual(target.formulas,['E3>D3']);
      assert.deepEqual(applied(doc,'D3').map(i=>i.id),[target.id]);
      assert.equal(grid(doc,3,4).conditionalFormatting.style.color,'#ABCDEF');
    });
  } finally { s.close(); }
});

test('C-050 missing type is inert, survives unrelated edits and can be deleted or repaired explicitly',()=>{
  const s=blank(bookName);
  try {
    batch(s,set('A1',1),set('A2',2));
    s.apply(visual(bar,1,{stopIfTrue:true}));
    s.apply(add('expression',['A1:A2'],2,{formulas:['A1>0'],format:{color:'#AA0000'}}));
    const path='xl/worksheets/sheet1.xml';
    const source=s.serialize();
    verifyMissing(source,path,bookName);
    const old=open(bookName,withoutType(source,path).bytes);
    try {
      const [damaged,good]=rules(old);
      assert.deepEqual(applied(old,'A1').map(i=>i.id),[good.id]);
      assert.deepEqual(grid(old).conditionalFormatting.ruleIds,[good.id]);
      unchanged(old,update(good,{priority:1}),/cfRule\[1\]\/@type/u);
      unchanged(old,copy('A1','D5'),/type/u);
      old.apply(update(good,{formulas:['A1>1']}));
      old.apply(add('expression',['D7'],3,{formulas:['D7>0']}));
      roundtrip(old,true,doc=>{
        assert.equal(issues(doc).length,1);
        assert.equal(rules(doc)[0].priority,1);
        assert.equal(rules(doc)[0].type,undefined);
        assert.deepEqual(rules(doc)[1].formulas,['A1>1']);
        assert.deepEqual(rules(doc)[2].ranges,['D7']);
      });
      assert.ok(old.undo());
      assert.ok(old.undo());
      old.apply(set('B1',17));
      roundtrip(old,true,doc=>{
        assert.equal(issues(doc).length,1);
        assert.equal(query(doc,'cell',{cell:'B1'}).cell.value,17);
        assert.equal(rules(doc)[0].type,undefined);
      });
      old.apply(del(damaged));
      roundtrip(old,true,doc=>{
        assert.equal(issues(doc).length,0);
        assert.deepEqual(rules(doc).map(r=>[r.priority,r.type]),[[1,'expression']]);
        assert.equal(grid(doc).conditionalFormatting.style.color,'#AA0000');
      });
      assert.ok(old.undo());
      assert.equal(issues(old).length,1);
    } finally { old.close(); }
  } finally { s.close(); }
});

test('C-050 cell and range copy from the middle of a rule translate from the original anchor',()=>{
  const s=blank(bookName);
  try {
    batch(s,set('A1',9),set('A2',10),set('A3',11),set('B1',4),set('B2',11),set('E3',20),set('H5',24));
    s.apply(add('expression',['A1:A3'],1,{formulas:['AND(B1>A1,$A$1>0)'],format:{bold:true}}));
    s.apply(copy('A2','D3'));
    s.apply({kind:'sheet.copyRange',sourceSheetId:first,destinationSheetId:first,range:'A2:A3',destinationCell:'G5',paste:'all'});
    roundtrip(s,true,doc=>{
      const [original,cell,block]=rules(doc);
      assert.deepEqual([original.formulas[0],cell.formulas[0],block.formulas[0]],
        ['AND(B1>A1,$A$1>0)','AND(E3>D3,$A$1>0)','AND(H5>G5,$A$1>0)']);
      assert.deepEqual(applied(doc,'D3').map(i=>i.id),[cell.id]);
      assert.deepEqual(applied(doc,'G5').map(i=>i.id),[block.id]);
    });
  } finally {s.close()}
});

test('C-050 a rank does not replace the rule type, including on imported rules',()=>{
  const s=blank(bookName);
  try {
    s.apply(set('A1',7));
    s.apply(add('top10',['A1'],1,{rank:1,format:{bold:true}}));
    verifyMissing(s.serialize(),'xl/worksheets/sheet1.xml',bookName);
  } finally { s.close(); }
});

test('C-050 visual stopIfTrue also gates conditional number formats until deletion',()=>{
  const source=blank(bookName);
  let bytes;
  try {
    batch(source,set('A1',0.25),set('A2',0.75));
    source.apply(visual(bar,1,{stopIfTrue:true}));
    source.apply(add('expression',['A1:A2'],2,{formulas:['A1>0'],format:{bold:true}}));
    const parts=unzipSync(source.serialize());
    const styles='xl/styles.xml';
    const xml=strFromU8(parts[styles]);
    const changed=xml.replace(/<\/(\w+:)?dxf>/u,(_,prefix='')=>
      '<'+prefix+'numFmt numFmtId="164" formatCode="0%"/></'+prefix+'dxf>');
    assert.notEqual(xml,changed);
    parts[styles]=strToU8(changed);
    bytes=Buffer.from(zipSync(parts));
  } finally {source.close();}
  for(const preview of [true,false]){
    const s=open(bookName,bytes,{preview});
    try {
      const [high,low]=rules(s);
      assert.equal(low.differentialStyle.numberFormat.code,'0%');
      const check=active=>doc=>{
        const cell=query(doc,'cell',{cell:'A1'}).cell;
        assert.equal(cell.value,0.25);
        assert.equal(cell.formattedValue==='25%',active);
        assert.equal(details(doc,'A1').numberFormat==='0%',active);
        if(preview) {
          assert.equal(grid(doc).value==='25%',active);
          assert.equal(paper(doc,'A1').value==='25%',active);
        }
      };
      roundtrip(s,preview,check(false));
      s.apply(del(high));
      roundtrip(s,preview,check(true));
      s.apply(del(low));
      roundtrip(s,preview,check(false));
    } finally {s.close();}
  }
});
