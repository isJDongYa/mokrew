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
import { test } from 'node:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

const runtime=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree','node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime');
const load=name=>import(pathToFileURL(resolve(runtime,name+'.js')).href);
const {createEmptyXlsxDocumentSession:blank,createXlsxDocumentSession:open}=await load('session');
const {parseXlsxWorksheetDataValidations:parseValidation}=await load('spreadsheet/dataValidation');
const {parseOoxmlXml}=await import(pathToFileURL(resolve(runtime,'../../../../document/dist/opc/ooxml/xmlAst.js')).href);
const first='workbook:sheet:1', second='workbook:sheet:2', name='validation.xlsx', page='xl/worksheets/sheet1.xml';
const fixtures=process.env.MOKREW_XLSX_FIXTURES;
const source=value=>({kind:'sheet.setCell',sheet:second,cell:'A1',value});
const set=(cell,value,sheet=first)=>({kind:'sheet.setCell',sheet,cell,value});
const formula=(cell,text,sheet=first)=>({...set(cell,null,sheet),formula:{kind:'normal',text}});
const typedDate=(cell,iso)=>({kind:'sheet.setTypedCell',sheetId:first,cell,content:{kind:'date',iso}});
const matrix=(startCell,values,sheet=first)=>({kind:'sheet.setRange',sheet,startCell,values});
const batch=(...commands)=>({kind:'document.batch',commands});
const add=(type,ranges,formula1,options={})=>({kind:'sheet.setDataValidation',sheetId:first,source:'base',
  type,ranges,formula1,showErrorMessage:true,...options});
const update=(rule,fields)=>({...rule,kind:'sheet.setDataValidation',sheetId:first,validationId:rule.id,...fields});
const remove=rule=>({kind:'sheet.deleteDataValidation',sheetId:first,validationId:rule.id});
const sheet=(s,id=first)=>s.ast().worksheets.get(id);
const rules=s=>sheet(s).dataValidations;
const cf=s=>sheet(s).conditionalFormattingRules;
const query=(s,scope,options={},sheetId=first)=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope,sheetId,...options}}).xlsx;
const details=(s,cell)=>query(s,'details',{cell});
const cellValue=(s,cell,sheetId)=>query(s,'cell',{cell},sheetId).cell;
const review=(s,command)=>s.readWorkbookView({view:'validateInput',command});
const options=(s,cell)=>s.readWorkbookView({view:'validationOptions',sheet:first,cell});
const grid=(s,row=1,column=1)=>s.readWorkbookView({view:'grid',sheet:first,rowStart:row,rowCount:1,columnStart:column,columnCount:1}).rows[0].cells[0];

function checkSaved(s,preview,verify) {
  verify(s);
  for (const mode of ['incremental','full']) {
    const bytes=s.compile({mode}).bytes;
    const doc=open(name,bytes,{preview});
    try {verify(doc,strFromU8(unzipSync(bytes)[page]));} finally {doc.close();}
  }
}
function rejected(s,command,pattern=/validation|warning|XLSX/u) {
  const before=s.ast(),status=s.state(),trail=s.auditTrail();
  assert.throws(()=>s.apply(command),pattern);
  assert.equal(s.ast(),before);
  assert.deepEqual(s.state(),status);
  assert.deepEqual(s.auditTrail(),trail);
}
function patch(bytes,path,edit){
  const parts=unzipSync(bytes),xml=strFromU8(parts[path]),updated=edit(xml);
  assert.notEqual(updated,xml);
  parts[path]=strToU8(updated);
  return Buffer.from(zipSync(parts));
}

for(const preview of [true,false]){
  test('C-051 list, number, date, length, custom, blanks and final-state validation, preview='+preview,()=>{
    const s=blank(name,{preview});
    try {
      s.apply(batch(
        add('list',['A2:A3','A5'],'"Ready,Hold,来访"',{allowBlank:true}),
        add('whole',['B2:B3'],'1',{formula2:'5'}),
        add('decimal',['C2:C3'],'0.25',{operator:'greaterThan'}),
        add('textLength',['D2:D3'],'3',{operator:'equal'}),
        add('date',['E2:E3'],'DATE(2024,2,28)',{formula2:'DATE(2024,3,1)'}),
        add('custom',['F2:F3','F5'],'AND(ISNUMBER(F2),F2>=G2)',{source:'x14'}),
        add('time',['H2:H3'],'TIME(8,0,0)',{formula2:'TIME(17,0,0)'})));
      assert.deepEqual(options(s,'A5').options,['Ready','Hold','来访']);
      const checks=[
        [set('A2','ready'),null],[set('A2','Other'),'not-in-list'],[set('A2',''),null],
        [set('B2',1),null],[set('B2',5),null],[set('B2',5.1),'not-whole'],[set('B2',0),'constraint-failed'],
        [set('B2',true),'not-numeric'],[set('B2',''),'blank-not-allowed'],[formula('B2','1+5'),'constraint-failed'],
        [set('C2',0.25),'constraint-failed'],[set('C2',0.251),null],[set('C2','  '),'not-numeric'],
        [set('D2','一二三'),null],[set('D2','一二'),'constraint-failed'],
        [typedDate('E2','2024-02-29'),null],[typedDate('E2','2024-03-02'),'constraint-failed'],
        [set('H2',0.5),null],[set('H2',0.75),'constraint-failed'],
      ];
      for(const [cmd,reason] of checks){
        const result=review(s,cmd);
        assert.equal(result.issues[0]?.reason??null,reason,JSON.stringify(cmd));
      }
      const ok=matrix('A2',[['Hold',1,1.5,'一二三',45351,5,5,0.5],['来访',5,2,'abc',45352,7,6,0.6]]);
      assert.deepEqual(review(s,ok).issues,[]);
      s.apply(ok);
      s.apply(batch(set('F5',12),set('G5',11)));
      const invalid=matrix('A2',[['No',5.1,0,'一二',45349,4,5,0.7]]);
      const {issues,approval}=review(s,invalid);
      assert.deepEqual(issues.map(i=>i.cell),['A2','B2','C2','D2','E2','F2']);
      rejected(s,{...invalid,validationApproval:approval});
      rejected(s,batch(set('F5',6),set('G5',7)));
      const plan=s.prepare(invalid);
      assert.equal(plan.status,'blocked');
      assert.throws(()=>s.commit(plan.token,{approved:true}),{code:'XLSX_VALIDATION'});
      checkSaved(s,preview,doc=>{
        for(const cell of ['A2','B2','C2','D2','E2','F2','F3','H2','F5'])assert.equal(details(doc,cell).validation,'valid',cell);
        assert.equal(cellValue(doc,'B2').value,1);
        assert.equal(cellValue(doc,'G5').value,11);
        assert.equal(details(doc,'F5').items[0].source,'x14');
        if(preview)assert.equal(grid(doc,2,1).value,'Hold');
      });
      s.apply(set('B2',null));
      assert.equal(details(s,'B2').validation,'invalid');
      assert.equal(details(s,'B2').items[0].reason,'blank-not-allowed');
      assert.ok(s.undo());
      s.apply(remove(rules(s).find(r=>r.type==='whole')));
      s.apply(set('B2',42));
      checkSaved(s,preview,doc=>{
        assert.equal(details(doc,'B2').validation,'unconstrained');
        assert.equal(cellValue(doc,'B2').value,42);
      });
    }finally{s.close();}
  });

  test('C-051 warnings, information, stale approvals, advisory and blocked rules, preview='+preview,()=>{
    const s=blank(name,{preview});
    try {
      s.apply(batch(...['warning','information','stop'].map((errorStyle,i)=>
        add('whole',['A'+(1+i)],'0',{operator:'greaterThan',errorStyle})),
        add('whole',['A4'],'0',{operator:'greaterThan',showErrorMessage:false})));
      const command=matrix('A1',[[-1],[-2],[1],[-4]]);
      const {issues,approval}=review(s,command);
      assert.deepEqual(issues.map(i=>[i.cell,i.severity]),[['A1','warning'],['A2','information']]);
      rejected(s,command);
      rejected(s,{...matrix('A1',[[-2],[-2],[1],[-4]]),validationApproval:approval});
      const blocked=matrix('A1',[[-1],[-2],[-3],[-4]]);
      rejected(s,{...blocked,validationApproval:review(s,blocked).approval});
      const staged=s.prepare(command);
      assert.equal(staged.status,'confirmation');
      assert.throws(()=>s.commit(staged.token),{code:'XLSX_VALIDATION'});
      rejected(s,{...command,validationApproval:approval});
      const current=review(s,command).approval;
      s.apply({...command,validationApproval:current});
      checkSaved(s,preview,doc=>{
        assert.deepEqual([1,2,3,4].map(i=>details(doc,'A'+i).validation),['invalid','invalid','valid','invalid']);
        assert.equal(details(doc,'A4').items[0].enforced,false);
      });
      assert.ok(s.undo());
      rejected(s,{...command,validationApproval:approval});
      const next=s.prepare(command);
      s.commit(next.token,{approved:true});
      assert.equal(cellValue(s,'A1').value,-1);
      const stale=review(s,set('A1',-3)).approval;
      s.apply(set('B1',2));
      rejected(s,{...set('A1',-3),validationApproval:stale});
    }finally{s.close();}
  });

  test('C-058 live cross-sheet rule reads stay distinct from cell caches, preview='+preview,()=>{
    const s=blank(name,{preview});
    try{
      s.apply({kind:'workbook.addSheet',name:'Other data'});
      s.apply(batch(source(8),set('B1','Open',second),set('B2','New',second),
        formula('C1','A1+1',second),set('A2','Open'),set('D2',10),set('D3',10),
        formula('E2','1+9'),set('A3','New'),
        add('list',['A2:A3'],"'Other data'!$B$1:$B$2",{source:'x14'}),
        add('custom',['D2:D3'],"D2>'Other data'!$C$1"),
        {kind:'sheet.setConditionalFormattingRule',sheetId:first,type:'expression',priority:1,ranges:['D2:E3'],
          formulas:["D2>'Other data'!$C$1"],format:{color:'#AABBCC'}}));
      const inspect=(doc,changed)=>{
        const ast=doc.ast();
        assert.deepEqual(options(doc,'A2').options,[changed?'Closed':'Open','New']);
        assert.equal(details(doc,'A2').validation,changed?'invalid':'valid');
        assert.equal(details(doc,'A3').validation,'valid');
        for(const cell of ['D2','D3','E2']){
          const d=details(doc,cell);
          if(cell!=='E2')assert.equal(d.validation,changed?'invalid':'valid');
          assert.equal(d.ruleEvaluationSource,'current-ast');
          assert.equal(d.items.some(i=>i.kind==='conditional'),!changed);
          if(cell==='E2')assert.equal(d.cellValueSource,cellValue(doc,cell).resultSource);
          else assert.equal(d.cellValueSource,'literal');
        }
        if(preview)assert.equal(grid(doc,2,4).conditionalFormatting?.style.color,changed?undefined:'#AABBCC');
        assert.equal(doc.ast(),ast);
      };
      checkSaved(s,preview,doc=>inspect(doc,false));
      s.apply(batch(set('B1','Closed',second),source(12)));
      checkSaved(s,preview,doc=>inspect(doc,true));
      assert.equal(review(s,set('D3',11)).issues[0].reason,'custom-formula-false');
      assert.equal(review(s,set('A2','Closed')).issues.length,0);
      assert.ok(s.undo());inspect(s,false);
      assert.ok(s.redo());inspect(s,true);
    }finally{s.close();}
  });
}

const sml='http://schemas.openxmlformats.org/spreadsheetml/2006/main', rel='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
function strictBytes(bytes) {
  const parts=unzipSync(bytes);
  for(const part of Object.keys(parts))parts[part]=strToU8(strFromU8(parts[part])
    .replaceAll(sml,'http://purl.oclc.org/ooxml/spreadsheetml/main')
    .replaceAll(rel,'http://purl.oclc.org/ooxml/officeDocument/relationships'));
  return Buffer.from(zipSync(parts));
}
function countCheck(doc,xml,expected,position={}){
  const model=sheet(doc);
  const xmlCollections=xml && (()=>{
    const root=parseOoxmlXml(xml).children.find(node=>node.kind==='element');
    return parseValidation(root,first,root.name.namespaceUri).collections;
  })();
  for(const flavor of ['base','x14']){
    const group=model.dataValidationCollections[flavor];
    if(xml)assert.deepEqual(xmlCollections[flavor],group);
    if(expected[flavor]===undefined){assert.equal(group,undefined);continue;}
    const all=rules(doc).filter(rule=>rule.source===flavor);
    const item=query(doc,'object',{query:all[0].id});
    assert.deepEqual(item.collection,group);
    const [x=0,y=0]=position[flavor]??[];
    assert.deepEqual([group.count,group.actualCount,group.xWindow,group.yWindow],[expected[flavor],all.length,x,y]);
  }
}

for(const strict of [false,true])test('S-32 C-051 count and prompt coordinates across base and x14, strict='+strict,()=>{
  const seed=blank(name);
  let bytes;
  try{
    seed.apply(batch(add('whole',['A1:A2','A4'],'0',{operator:'greaterThan',showInputMessage:true,prompt:'Positive'}),
      add('list',['B1'],'"Red,Blue"',{source:'x14',showInputMessage:true,prompt:'Color'})));
    checkSaved(seed,true,(doc,xml)=>countCheck(doc,xml,{base:1,x14:1}));
    bytes=patch(seed.serialize(),page,xml=>xml.replaceAll(/(<(?:\w+:)?dataValidations\b[^>]*?) count="1"/gu,'$1'));
  }finally{seed.close();}
  if(strict)bytes=strictBytes(bytes);
  const s=open(name,bytes,{preview:false});
  try{
    assert.equal(s.ast().workbook.conformance,strict?'strict':'transitional');
    assert.deepEqual(Buffer.from(s.serialize()),bytes);
    checkSaved(s,false,(doc,xml)=>{
      countCheck(doc,xml,{base:0,x14:0});
      for(const group of Object.values(sheet(doc).dataValidationCollections)){
        assert.equal(group.actualCount,1);assert.equal(group.explicitXWindow,false);
      }
    });
    const [base,x14]=rules(s);
    s.apply(add('whole',['C1'],'3',{operator:'equal',collection:{xWindow:81,yWindow:125}}));
    s.apply(add('decimal',['D1'],'2',{source:'x14',operator:'greaterThan',collection:{xWindow:0,yWindow:65535}}));
    checkSaved(s,false,(doc,xml)=>{
      countCheck(doc,xml,{base:2,x14:2},{base:[81,125],x14:[0,65535]});
      assert.equal(sheet(doc).dataValidationCollections.x14.explicitXWindow,true);
    });
    for(const xWindow of [-1,65536,0.5])rejected(s,update(base,{collection:{xWindow}}),/xWindow/u);
    s.apply(update(base,{source:'x14',collection:{xWindow:null,yWindow:null,disablePrompts:true}}));
    checkSaved(s,false,(doc,xml)=>{
      countCheck(doc,xml,{base:1,x14:3},{base:[81,125]});
      assert.equal(sheet(doc).dataValidationCollections.x14.disablePrompts,true);
      assert.equal(sheet(doc).dataValidationCollections.x14.explicitXWindow,false);
      assert.deepEqual(options(doc,'B1').options,['Red','Blue']);
    });
    s.apply(remove(x14));
    checkSaved(s,false,(doc,xml)=>countCheck(doc,xml,{base:1,x14:2},{base:[81,125]}));
    for(const rule of rules(s))s.apply(remove(rule));
    checkSaved(s,false,(doc,xml)=>{
      countCheck(doc,xml,{});
      if(xml)assert.doesNotMatch(xml,/dataValidations|CCE6A557/gu);
    });
    assert.ok(s.undo());
    checkSaved(s,false,(doc,xml)=>countCheck(doc,xml,{x14:1}));
  }finally{s.close();}
});

test('S-32 missing counts are distinct from invalid explicit values, default scalar attributes are readable',()=>{
  const element=(fields,raw='<dataValidation sqref="A1 B3:B5"/>')=>{
    const root=parseOoxmlXml('<worksheet xmlns="'+sml+'"><dataValidations '+fields+'>'+raw+'</dataValidations></worksheet>').children[0];
    return parseValidation(root,first,sml);
  };
  const {collections,validations:[rule]}=element('');
  assert.equal(collections.base.count,0);assert.equal(collections.base.actualCount,1);
  assert.deepEqual([rule.type,rule.operator,rule.imeMode,rule.errorStyle],['none','between','noControl','stop']);
  assert.deepEqual([rule.allowBlank,rule.showDropDown,rule.showInputMessage,rule.showErrorMessage],[false,false,false,false]);
  for(const attr of ['count="0"','count="2"','count="1.2"','xWindow="-1"','yWindow="65536"'])
    assert.throws(()=>element(attr),/count|window|xWindow/iu);
  for(const xml of ['', '<dataValidation/>','<dataValidation sqref="A1" type="list"/>',
    '<dataValidation sqref="A1" type="whole"><formula1>2</formula1></dataValidation>'])
    assert.throws(()=>element('',xml),/1 to|sqref|formula/u);
});

test('C-051 validation transfer rebases both formulas at clipped multi-area anchors',()=>{
  for(const source of ['base','x14']){
    const s=blank(name);
    try{
      s.apply(add('whole',['A1:A3','A5'],'B1',{formula2:'$C1',source}));
      const copy=(sourceCell,destinationCell)=>({kind:'sheet.copyCell',sourceSheetId:first,destinationSheetId:first,
        sourceCell,destinationCell,paste:'validation'});
      s.apply(copy('A2','D4'));
      s.apply({kind:'sheet.copyRange',sourceSheetId:first,destinationSheetId:first,range:'A2:A3',destinationCell:'G5',paste:'validation'});
      s.apply(copy('Z1','A1'));
      s.apply(batch(set('E4',2),set('C4',6),set('B2',1),set('C2',2),set('H5',3),set('C5',7)));
      checkSaved(s,true,(doc,xml)=>{
        countCheck(doc,xml,{[source]:3});
        const groups=rules(doc).map(r=>[r.ranges,r.formula1,r.formula2]);
        assert.deepEqual(groups,[[['A2:A3','A5'],'B2','$C2'],[['D4'],'E4','$C4'],[['G5:G6'],'H5','$C5']]);
        for(const [cell,min,max] of [['A2',1,2],['D4',2,6],['G5',3,7]]){
          assert.deepEqual(review(doc,set(cell,min)).issues,[]);
          assert.equal(review(doc,set(cell,max+1)).issues[0].severity,'stop');
        }
      });
    }finally{s.close();}
  }
});

test('C-058 unavailable enforced source cannot silently accept arbitrary writes',()=>{
  const s=blank(name,{preview:false});
  try{
    s.apply(set('A1','Existing'));
    s.apply(add('list',['A1'],"'No such sheet'!$A$1:$A$2",{source:'x14'}));
    checkSaved(s,false,doc=>{
      assert.equal(options(doc,'A1').issue,'list-source-unavailable');
      assert.equal(details(doc,'A1').validation,'unavailable');
      assert.equal(review(doc,set('A1','New')).issues[0].reason,'list-source-unavailable');
      rejected(doc,set('A1','New'));
    });
  }finally{s.close();}
});

test('C-058 manually cached source stays tagged while cross-sheet rules read the current AST',()=>{
  const s=blank(name,{preview:false});
  try{
    s.apply({kind:'workbook.addSheet',name:'Other data'});
    s.apply(batch(source(2),formula('B1','A1+1',second),set('A1',4),
      add('custom',['A1'],"A1>'Other data'!$B$1"),
      {kind:'sheet.setConditionalFormattingRule',sheetId:first,type:'expression',priority:1,ranges:['A1'],
        formulas:["A1>'Other data'!$B$1"],format:{bold:true}}));
    s.apply({kind:'workbook.setCalculation',mode:'manual'});
    s.apply(source(6));
    checkSaved(s,false,doc=>{
      const cached=cellValue(doc,'B1',second);
      assert.equal(cached.value,3);
      assert.equal(cached.calculationIssue.code,'MANUAL');
      const d=details(doc,'A1');
      assert.equal(d.ruleEvaluationSource,'current-ast');
      assert.equal(d.validation,'invalid');
      assert.equal(d.items.some(i=>i.kind==='conditional'),false);
      assert.equal(cellValue(doc,'B1',second).value,3);
    });
    s.apply({kind:'workbook.recalculate'});
    assert.equal(cellValue(s,'B1',second).value,7);
    assert.equal(details(s,'A1').validation,'invalid');
  }finally{s.close();}
});

const linkNs='http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
const xm='http://schemas.microsoft.com/office/excel/2006/main';
const child=(node,key,ns)=>node.children.filter(n=>n.kind==='element'&&n.name.localName===key&&n.name.namespaceUri===ns);
const xmlText=node=>node.children.map(c=>c.value).join('');
const attribute=(node,key)=>node.attributes.find(item=>item.name.localName===key)?.value;
function checkLinks(doc,xml,expected,id=first) {
  const pairs=sheet(doc,id).conditionalFormattingRules.filter(r=>r.linkedDataBarId);
  assert.equal(pairs.length,expected);
  assert.equal(new Set(pairs.map(r=>r.linkedDataBarId)).size,expected);
  for(const r of pairs)assert.equal(query(doc,'object',{query:r.id},id).rule.linkedDataBarId,r.linkedDataBarId);
  if (!xml) return;
  const root=parseOoxmlXml(xml).children.find(node=>node.kind==='element'),ns=root.name.namespaceUri;
  const elems=(node,key)=>child(node,key,ns);
  const extensions=node=>elems(node,'extLst').flatMap(list=>elems(list,'ext'));
  const classic=elems(root,'conditionalFormatting').flatMap(g=>elems(g,'cfRule').flatMap(r=>
    extensions(r).flatMap(ext=>child(ext,'id',linkNs).map(marker=>[xmlText(marker),attribute(g,'sqref')]))));
  const extended=extensions(root).flatMap(ext=>child(ext,'conditionalFormattings',linkNs))
    .flatMap(group=>child(group,'conditionalFormatting',linkNs))
    .flatMap(g=>child(g,'cfRule',linkNs).filter(r=>attribute(r,'priority')===undefined)
      .map(r=>[attribute(r,'id'),xmlText(child(g,'sqref',xm)[0])]));
  const wanted=pairs.map(r=>[r.linkedDataBarId,r.ranges.join(' ')]).sort();
  assert.deepEqual(classic.sort(),wanted);
  assert.deepEqual(extended.sort(),wanted);
}
if(fixtures) {
  const file=readFileSync(resolve(fixtures,'xlsx-93-native-range-rules.xlsx'));
  const edit=(r,fields)=>({...r,kind:'sheet.setConditionalFormattingRule',sheetId:first,ruleId:r.id,...fields});
  const del=r=>({kind:'sheet.deleteConditionalFormattingRule',sheetId:first,ruleId:r.id});
  test('S-32 native and x14 associations survive retargeting, editing, deletion and undo',()=>{
    const s=open(name,file);
    try{
      const [bar]=cf(s);
      const key=bar.linkedDataBarId;
      assert.equal(key,'{05636653-05A3-482F-AB48-8E17A680ADDB}');
      s.apply(edit(bar,{ranges:['A2:A3','A5'],visual:{...bar.visual,minLength:0,maxLength:100,showValue:false,
        thresholds:[{type:'num',value:'0'},{type:'formula',value:'$A$5'}]}}));
      checkSaved(s,true,(doc,xml)=>{
        checkLinks(doc,xml,1);
        countCheck(doc,xml,{base:1,x14:1});
        const actual=cf(doc)[0];
        assert.equal(actual.linkedDataBarId,key);
        assert.equal(actual.visual.minLength,0);assert.equal(actual.visual.maxLength,100);
        assert.equal(actual.visual.showValue,false);
        assert.equal(actual.visual.thresholds[1].value,'$A$5');
        assert.equal(grid(doc,5).conditionalFormatting.visuals[0].percentage,100);
        if(xml){
          assert.match(xml,/<x:dataBar minLength="10" maxLength="90"/u);
          assert.match(xml,/<x14:dataBar minLength="0" maxLength="100"/u);
          assert.match(xml,/<xm:f[^>]*>\$A\$5<\/xm:f>/u);
        }
      });
      s.apply(del(bar));
      checkSaved(s,true,(doc,xml)=>{
        checkLinks(doc,xml,0);countCheck(doc,xml,{base:1,x14:1});
        if(xml)assert.doesNotMatch(xml,/78C0D931|B025F937/u);
      });
      assert.ok(s.undo());
      checkSaved(s,true,(doc,xml)=>checkLinks(doc,xml,1));
      s.apply(edit(cf(s)[0],{type:'expression',visual:undefined,formulas:['A2>0']}));
      checkSaved(s,true,(doc,xml)=>{
        checkLinks(doc,xml,0);
        assert.equal(cf(doc)[0].type,'expression');
        if(xml)assert.doesNotMatch(xml,/78C0D931|B025F937/u);
      });
    }finally{s.close();}
  });
  test('S-32 single cell and range copies allocate fresh paired identities without dropping extension settings',()=>{
    const s=open(name,file,{preview:false});
    try{
      s.apply({kind:'sheet.copyCell',sourceSheetId:first,destinationSheetId:first,sourceCell:'A3',destinationCell:'G3',paste:'all'});
      s.apply({kind:'sheet.copyRange',sourceSheetId:first,destinationSheetId:first,range:'A2:A4',destinationCell:'H2',paste:'all'});
      s.apply({kind:'sheet.copyRange',sourceSheetId:first,destinationSheetId:second,range:'A2:A4',destinationCell:'H2',paste:'all'});
      checkSaved(s,false,(doc,xml)=>{
        checkLinks(doc,xml,3);
        checkLinks(doc,xml && strFromU8(unzipSync(doc.serialize())['xl/worksheets/sheet2.xml']),1,second);
        if(xml)assert.equal(xml.match(/type="autoMin"/gu).length,3);
        assert.deepEqual(cf(doc).map(r=>r.ranges),[['A2:A5'],['G3'],['H2:H4']]);
      });
      s.apply(del(cf(s)[0]));
      checkSaved(s,false,(doc,xml)=>checkLinks(doc,xml,2));
    }finally{s.close();}
  });
  test('S-32 x14 with a priority is independent even when it reuses a paired id',()=>{
    const coexist=patch(file,page,xml=>xml.replace('<xm:sqref>A2:A5</xm:sqref>',
      '<x14:cfRule type="expression" priority="2" id="{05636653-05A3-482F-AB48-8E17A680ADDB}"><xm:f>A2&gt;0</xm:f></x14:cfRule><xm:sqref>A2:A5</xm:sqref>'));
    const s=open(name,coexist,{preview:false});
    try{
      s.apply(edit(cf(s)[0],{ranges:['A2:A3']}));
      s.apply({kind:'sheet.setConditionalFormattingRule',sheetId:first,type:'expression',priority:2,ranges:['D2'],
        formulas:['D2>1'],format:{bold:true}});
      checkSaved(s,false,(doc,xml)=>{
        checkLinks(doc,xml,1);
        assert.deepEqual(cf(doc).map(r=>r.priority),[1,3]);
        if(xml)assert.match(xml,/priority="2".*?<xm:sqref>A2:A5<\/xm:sqref>/su);
      });
      s.apply(del(cf(s)[0]));
      checkSaved(s,false,(doc,xml)=>{
        checkLinks(doc,xml,0);
        if(xml)assert.match(xml,/priority="2".*?<xm:sqref>A2:A5<\/xm:sqref>/su);
      });
    }finally{s.close();}
  });
}

if(process.env.XLSX_TEST_CHROME)test('C-051 browser validation dialog and prompt positioning on narrow and wide windows',async()=>{
  const {checkDialogs}=await import('./xlsx-sheet-dialog.mjs');
  await checkDialogs('sheet-validation',async function run(){
    try{
      const check=(ok,why)=>{if(!ok)throw Error(why)};
      const anchor=document.createElement('button');
      document.body.append(anchor);
      let popup,command;
      const app={language:'zh-CN',tr:k=>k==='confirm'?'确认':'取消',popups:{
        open:(_,node)=>{popup=node;document.body.append(node)},close:()=>popup.remove(),
      }};
      const open=rule=>tools.openSheetDataValidation(app,anchor,'workbook:sheet:1','C1:C3',rule,
        async item=>{command=item},()=>{});
      const input=label=>popup.querySelector('[aria-label="'+label+'"]');
      const set=(label,value)=>{
        const field=popup.querySelector(':is(select,textarea,input)[aria-label="'+label+'"]');
        check(field,'missing field '+label);
        field.value=value;field.dispatchEvent(new Event(field.tagName==='SELECT'?'change':'input',{bubbles:true}));
      };
      const submit=async()=>{popup.querySelector('[type="submit"]').click();await Promise.resolve()};
      open();
      check(input('允许').value==='none'&&input('数据').disabled,'any value from an unconfigured cell');
      set('允许','list');set('来源','Ready,,Hold');await submit();
      check(!command&&popup.textContent.includes('空项'),'empty list item accepted');
      // Native data validation retains intentional repetitions in a literal sequence.
      set('来源','Ready, Hold, Ready');
      popup.querySelectorAll('[role=tab]')[1].click();
      const toggle=input('选定单元格时显示输入信息');
      check(toggle.checked,'input message default');
      toggle.click();check(popup.querySelector('textarea[aria-label="输入信息"]').disabled,'toggle off');
      toggle.click();set('输入信息','Pick');
      popup.querySelectorAll('[role=tab]')[2].click();
      set('样式','warning');
      await submit();
      check(command.kind==='sheet.setDataValidation'&&command.formula1==='"Ready,Hold,Ready"'&&
        command.showInputMessage&&command.prompt==='Pick'&&command.errorStyle==='warning','list settings');
      open({...command,id:'test'});
      input('全部清除').click();await submit();
      check(command.kind==='sheet.deleteDataValidation'&&command.validationId==='test','delete rule');
      for(const type of ['whole','decimal','textLength','date','time','custom']){
        open();set('允许',type);
        if(type==='custom')set('公式','=C1>D1');
        else{
          set(type==='date'?'开始日期':type==='time'?'开始时间':'最小值','1');
          set(type==='date'?'结束日期':type==='time'?'结束时间':'最大值','4');
        }
        await submit();
        check(command.type===type&&command.formula1===(type==='custom'?'C1>D1':'1')&&
          command.formula2===(type==='custom'?undefined:'4'),'rule '+type);
      }
      const grid=document.createElement('div'),prompt=document.createElement('div');
      grid.style.cssText='position:fixed;left:25px;top:75px;width:280px;height:180px;transform-origin:top left';
      prompt.className='sheet-validation-prompt';prompt.textContent='Pick';
      document.body.append(grid);grid.append(prompt);
      for(const scale of [1,0.8]){
        grid.style.transform='scale('+scale+')';
        const pos=(settings,cell={left:30,top:40,bottom:60})=>{
          tools.positionValidationPrompt(prompt,grid,settings,cell);
          return prompt.getBoundingClientRect();
        };
        const follow=pos(),zero=pos({xWindow:0,yWindow:0});
        check(Math.abs(follow.left-(25+30*scale))<1&&Math.abs(follow.top-(75+62*scale))<1&&
          follow.left===zero.left&&follow.top===zero.top,'default position');
        const pinned=pos({xWindow:80,yWindow:115},{left:0,top:0,bottom:20});
        check(Math.abs(pinned.left-80)<1&&Math.abs(pinned.top-115)<1,'saved position');
        const edge=pos({xWindow:65535,yWindow:65535}),bounds=grid.getBoundingClientRect();
        check(edge.right<=bounds.right+1&&edge.bottom<=bounds.bottom+1,'outside grid');
      }
      document.body.innerText='UI_OK';
    }catch(error){document.body.innerText='UI_ERROR '+error.stack}
  });
});

if(process.env.MOKREW_XLSX_AGENT_TEST)test('C-051 C-058 Agent document_read, edit, reject, save and reopen use current rule owners',async()=>{
  const {RunningTree}=await import(pathToFileURL(resolve(runtime,'../../../../tree/dist/startup.js')).href);
  const {mkdirSync,mkdtempSync,realpathSync,rmSync,writeFileSync}=await import('node:fs');
  const {tmpdir}=await import('node:os');
  const temp=realpathSync(mkdtempSync(resolve(tmpdir(),'mokrew-validation-agent-')));
  const old=process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR=resolve(temp,'home');
  let tree;
  try{
    const project=resolve(temp,'project'),path=resolve(project,name);
    mkdirSync(project);
    const s=blank(name);
    try{
      s.apply({kind:'workbook.addSheet',name:'Other data'});
      s.apply(batch(source(4),set('A1',6)));
      writeFileSync(path,s.serialize());
    }finally{s.close();}
    tree=new RunningTree(resolve(temp,'runtime'));
    const {id:workspace}=await tree.dispatch('workspace.add',{name:'Validation',path:project});
    const openFile=()=>tree.dispatch('document.open',{workspace,path});
    let {id}=await openFile();
    const tool=async(name,input)=>{
      let result=await tree.dispatch('tool.invoke',{workspace,name,input:{id,...input}});
      if(result.detailResource)result=JSON.parse(tree.resources.bytes(result.detailResource).toString());
      if(!result.ok)throw Error(result.text);
      return JSON.parse(result.text);
    };
    const read=async()=>tool('document_read',{xlsx:{scope:'details',sheetId:first,cell:'A1'}});
    const edit=async command=>tool('document_edit',{revision:(await read()).document.revision,command});
    const inspect=async valid=>{
      const value=await read();
      assert.equal(value.content.kind,'xlsx.ast-selection');
      assert.equal(value.content.xlsx.validation,valid?'valid':'invalid');
      assert.equal(value.content.xlsx.ruleEvaluationSource,'current-ast');
      assert.equal(value.content.xlsx.items.some(item=>item.kind==='conditional'),valid);
      return value.document.revision;
    };
    await edit(batch(add('custom',['A1'],"A1>'Other data'!$A$1"),{
      kind:'sheet.setConditionalFormattingRule',type:'expression',priority:1,sheetId:first,ranges:['A1'],
      formulas:["A1>'Other data'!$A$1"],format:{bold:true}}));
    await inspect(true);
    await edit(source(9));
    const revision=await inspect(false);
    await assert.rejects(edit(set('A1',5)),/validation|验证|数据有效性/iu);
    assert.equal(await inspect(false),revision);
    await edit(set('A1',10));await inspect(true);
    await tool('document_save',{});
    await tree.dispatch('document.discard',{id});
    ({id}=await openFile());await inspect(true);
    const disk=open(name,readFileSync(path),{preview:false});
    try {assert.equal(cellValue(disk,'A1').value,10);assert.equal(details(disk,'A1').validation,'valid');}
    finally{disk.close();}
  }finally{
    if(tree)await tree.close();
    if(old===undefined)delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR=old;
    rmSync(temp,{recursive:true,force:true});
  }
});
