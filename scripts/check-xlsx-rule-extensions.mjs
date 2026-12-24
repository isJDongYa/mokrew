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
import {test,after} from 'node:test';
import {spawnSync} from 'node:child_process';
import {join,resolve} from 'node:path';
import {readFileSync,writeFileSync} from 'node:fs';
import {createHash} from 'node:crypto';
import {pathToFileURL} from 'node:url';
import {strFromU8 as text,strToU8 as xml,unzipSync,zipSync} from 'fflate';

const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree','node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime');
const load=path=>import(pathToFileURL(join(tree,path+'.js')));
const {createXlsxDocumentSession:open}=await load('session');
const {validateXlsxPackageForSave:validate}=await load('spreadsheet/validation');
const home=process.argv[2]??process.env.MOKREW_XLSX_FIXTURES;
assert.ok(home,'Supply the fixture directory');
const results={sources:[],edits:[],rejected:[]},schemaInput=[];
after(()=>{if(process.argv[3])writeFileSync(process.argv[3],JSON.stringify(results,null,2)+'\n')});
const inventory=String.raw`
from pathlib import Path
from xml.etree import ElementTree as et
import sys,json,zipfile
prefix='http://schemas.microsoft.com/office/'
xm=prefix+'excel/2006/main'
x14=prefix+'spreadsheetml/2009/9/main'
x12=prefix+'spreadsheetml/2011/1/ac'
names={xm:['f','ref','sqref'],x14:['conditionalFormattings','dataValidations','sparklineGroups','id'],x12:['list']}
seen={k:set() for labels in names.values() for k in labels}
manifest={}
cases=[
 'comparison-30-validation-release-register','unvalidated-30-validation-release-register',
 'xlsx-112-native-relative-owners','xlsx-131-excel-authored-sparklines',
 'xlsx-30-validation-release-register','xlsx-78-native-paste-all',
 'xlsx-91-drawing-sources','xlsx-93-native-range-rules',
 'xlsx-d2-quoted-20261218-085009','xlsx-d2-quoted-ext-20261218-085230',
]
for stem in cases:
 file=Path(sys.argv[1])/(stem+'.xlsx')
 with zipfile.ZipFile(file) as z:
  for path in z.namelist():
   if not path.endswith('.xml'):continue
   raw=z.read(path)
   if not any(namespace.encode() in raw for namespace in names):continue
   try:root=et.fromstring(raw)
   except et.ParseError:continue
   labels={'scope':[],'formulas':[],'ids':[],'hosts':[]}
   for owner in root.iter():
    for child in owner:
     for namespace,keys in names.items():
      if not child.tag.startswith('{'+namespace+'}'):continue
      key=child.tag.split('}')[1]
      if key not in keys:continue
      seen[key].add(file.name)
      if key in ('sqref','ref'):labels['scope'].append((child.text or '').strip().split())
      if key=='f':labels['formulas'].append((child.text or '').strip())
      if key=='id':labels['ids'].append(child.text)
      labels['hosts'].append([owner.tag.split('}')[-1],key,owner.get('uri')])
   if labels['hosts']:manifest.setdefault(file.name,{})[path]=labels
print(json.dumps([manifest,{k:len(v)for k,v in seen.items()}]))
`;
const python=process.env.MOKREW_XMLSCHEMA_PYTHON??'python3';
const input=spawnSync(python,['-c',inventory,home],{encoding:'utf8'});
assert.equal(input.status,0,input.stderr);
const [files,counts]=JSON.parse(input.stdout);
assert.deepEqual(counts,{f:8,ref:0,sqref:9,conditionalFormattings:1,dataValidations:6,sparklineGroups:4,id:1,list:2});
results.counts=counts;
const hash=data=>createHash('sha256').update(data).digest('hex');
const read=path=>readFileSync(join(home,path));
const source=n=>read(Object.keys(files).find(name=>name.startsWith('xlsx-'+n+'-')));
const page='xl/worksheets/sheet1.xml',first='workbook:sheet:1';
const xm='http://schemas.microsoft.com/office/excel/2006/main';
const cfUri='{78C0D931-6437-407D-A8EE-F0AAD7539E65}';
const dvUri='{CCE6A557-97BC-4B89-ADB6-D9C93CAAB3DF}';
const marker='{B025F937-C7B1-47D3-B67F-A62EFF666E3E}';
const guid='{05636653-05A3-482F-AB48-8E17A680ADDB}';
const sheetFor=(doc,part)=>doc.ast().workbook.sheets.find(s=>s.partPath===part).id;
const extension=(doc,sheetId=first)=>doc.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'extensions',sheetId}}).xlsx.items;
const rules=(doc,sheetId=first)=>doc.ast().worksheets.get(sheetId);
const insert=(beforeRow,count=1,sheetId=first)=>({kind:'sheet.insertRows',sheetId,beforeRow,count});
const remove=(startRow,count,sheetId=first)=>({kind:'sheet.deleteRows',sheetId,startRow,count});
const start=(t,raw)=>{
  const doc=open('Rules.xlsx',raw,{preview:false});
  t.after(()=>doc.close());return doc;
};
function change(pkg,from,to,path=page){
  const before=text(pkg[path]),after=before.replace(from,to);
  assert.notEqual(before,after,path+' '+from);pkg[path]=xml(after);
  return pkg;
}
function round(doc,check,label,paths=[page]){
  check(doc);
  for(const mode of ['incremental','full']){
    const saved=doc.compile({mode}).bytes,pkg=unzipSync(saved);
    validate(new Map(Object.entries(pkg)));
    for(const part of paths)schemaInput.push([label+' '+mode+' '+part,text(pkg[part]),true]);
    const again=open('Rules.xlsx',saved,{preview:false});
    try{check(again)}finally{again.close()}
  }
}
for(const [file,sheets]of Object.entries(files))test('S-G003-008 source '+file,t=>{
  const raw=read(file),doc=start(t,raw),initial=unzipSync(raw);
  for(const part of Object.keys(sheets))schemaInput.push(['original '+file+' '+part,text(initial[part]),true]);
  const verify=target=>{
    for(const [part,sample]of Object.entries(sheets)){
      const id=sheetFor(target,part);
      const inventory=target.ast().worksheets.get(id).extensions;
      assert.deepEqual(inventory.flatMap(i=>i.references?.map(r=>r.ranges)??[]),sample.scope);
      assert.deepEqual(inventory.flatMap(i=>i.formulas?.map(f=>f.formula)??[]),sample.formulas);
      assert.deepEqual(inventory.flatMap(i=>i.rules?.filter(r=>r.link==='linked').map(r=>r.id)??[]),sample.ids);
      assert.deepEqual(extension(target,id).map(e=>e.kind),inventory.map(i=>i.kind));
    }
  };
  verify(doc);
  doc.apply({kind:'sheet.setTypedCell',sheetId:sheetFor(doc,Object.keys(sheets)[0]),cell:'Z39',content:{kind:'number',value:19}});
  round(doc,verify,file,Object.keys(sheets));
  results.sources.push({file,sha256:hash(raw),sheets});
});

test('S-G006/028 linked data bar and standalone x14 rule move and disappear with their grid rows',t=>{
  const pkg=change(unzipSync(source(93)),'<xm:sqref>A2:A5</xm:sqref>',
    `<x14:cfRule type="expression" priority="10" id="${guid}"><xm:f>A2&gt;0</xm:f></x14:cfRule><xm:sqref>A2:A5</xm:sqref>`);
  const doc=start(t,zipSync(pkg));
  doc.apply(insert(2,2));assert.ok(doc.undo());assert.ok(doc.redo());
  round(doc,target=>{
    const ext=extension(target).find(i=>i.kind==='conditionalFormattings');
    assert.deepEqual(ext.rules.map(r=>r.link),['linked','standalone']);
    assert.deepEqual(ext.rules.map(r=>r.scope),[['A4:A7'],['A4:A7']]);
    assert.equal(ext.formulas[0].formula,'A4>0');
    assert.deepEqual(rules(target).conditionalFormattingRules.find(r=>r.linkedDataBarId===guid).ranges,['A4:A7']);
    assert.deepEqual(rules(target).dataValidations.find(i=>i.source==='x14').ranges,['C4:C7']);
  },'linked');
  results.edits.push(extension(doc));
  doc.apply(remove(4,4));
  round(doc,target=>{
    assert.ok(!extension(target).some(i=>i.kind==='conditionalFormattings'));
    assert.ok(!rules(target).conditionalFormattingRules.some(r=>r.linkedDataBarId));
  },'removed');
});

test('S-G003/005/008 date axis, series and location move with grid; group identity retained',t=>{
  const doc=start(t,source(91));
  const sheetId=sheetFor(doc,page);
  doc.apply(insert(11,2,sheetId));
  assert.deepEqual(extension(doc,sheetId).find(i=>i.kind==='sparklineGroups').formulas.map(i=>i.formula),
    [11,12,13].map(n=>"'Chart records'!B"+n+':E'+n));
  const dataSheet=doc.ast().workbook.sheets.find(s=>s.name==='Chart records');
  doc.apply(insert(11,2,dataSheet.id));
  round(doc,target=>{
    const ext=extension(target,sheetId).find(i=>i.kind==='sparklineGroups');
    assert.deepEqual(ext.formulas.map(i=>i.formula),[13,14,15].map(n=>"'Chart records'!B"+n+':E'+n));
    assert.deepEqual(ext.references.map(i=>i.ranges),[['H17'],['H18']]);
  },'date-axis');
  results.edits.push(extension(doc,sheetId));
});

test('S-G004/005 adjust and preserve generic references in an opaque extension',t=>{
  const foreign=`<x:ext uri="urn:local:range"><v:data xmlns:v="urn:local:range" xmlns:xm="${xm}">`+
    '<xm:ref adjust="1">A3:B4</xm:ref><xm:sqref adjust="true" edited="1" split="true">C2 D5</xm:sqref>'+
    '<xm:ref adjust="false">B2</xm:ref><v:ref>B2</v:ref></v:data></x:ext>';
  const pkg=change(unzipSync(source(93)),/<x:ext uri="\{78C0D931-/u,foreign+'$&');
  const doc=start(t,zipSync(pkg));
  doc.apply(insert(2,2));
  round(doc,target=>{
    const [a,b,c]=extension(target).find(i=>i.uri==='urn:local:range').references;
    assert.deepEqual(a.ranges,['A5:B6']);
    assert.deepEqual(b.ranges,['C4','D7']);
    assert.ok(a.adjusted&&b.adjusted&&b.edited&&b.split);
    assert.deepEqual(c.ranges,['B2']);assert.equal(c.adjusted,false);
    assert.ok(text(unzipSync(target.serialize())[page]).includes('<v:ref>B2</v:ref>'));
  },'generic');
  results.edits.push(extension(doc).find(i=>i.uri==='urn:local:range'));
  const digest=hash(doc.serialize());
  assert.throws(()=>doc.apply(remove(5,2)),/cannot preserve adjusted/u);
  assert.equal(hash(doc.serialize()),digest);
});

test('S-G066 keep incompatible source hosts intact until edited, then migrate losslessly',t=>{
  const make=(value,flags='',settings='')=>{
    const pkg=change(unzipSync(source(93)),/<x14:dataValidations count="1"><x14:dataValidation [\s\S]+?<\/x14:dataValidation>/,
      '<x14:dataValidations count="1"'+settings+'><x14:dataValidation type="list" xr:uid="'+guid+'">'+
      '<x12ac:list xmlns:x12ac="http://schemas.microsoft.com/office/spreadsheetml/2011/1/ac">'+value+
      '</x12ac:list><xm:sqref'+flags+'>C2:C5</xm:sqref></x14:dataValidation>');
    return zipSync(pkg);
  };
  const original='"Green, blue","Two ""quoted""","Plain"';
  const command={kind:'sheet.setDataValidation',sheetId:first,source:'x14',type:'list',ranges:['C2:C5'],listText:'"Cherry, ripe","Other"'};
  const issues=book=>book.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'diagnostics',sheetId:first}}).xlsx.items;
  for(const [i,v]of [original,'"Green, blue","Two ""quoted""","One, ""Two""","_x005F_x0041_"'].entries()){
    const raw=make(v),doc=start(t,raw);
    assert.equal(hash(doc.serialize()),hash(raw));
    const legacy=rules(doc).dataValidations.find(rule=>rule.uid===guid);
    assert.equal(legacy.source,'x14');
    assert.ok(issues(doc).some(w=>w.code==='XLSX_VALIDATION_LIST_HOST'&&w.sourceNodeId===legacy.id));
    for(const mode of ['incremental','full']){
      const saved=doc.compile({mode}).bytes;
      const host=bytes=>text(unzipSync(bytes)[page]).match(/<x14:dataValidations [\s\S]+?<\/x14:dataValidations>/u)[0];
      assert.equal(host(saved),host(raw));
      schemaInput.push(['retained legacy '+i+' '+mode,text(unzipSync(saved)[page]),true]);
    }
    doc.apply({...command,validationId:legacy.id});
    assert.ok(doc.undo());
    assert.equal(rules(doc).dataValidations.find(rule=>rule.uid===guid).source,'x14');
    assert.ok(doc.redo());
    round(doc,target=>{
      const moved=rules(target).dataValidations.find(rule=>rule.uid===guid);
      assert.equal(moved.source,'base');assert.equal(moved.listText,command.listText);
      assert.ok(!issues(target).some(w=>w.code==='XLSX_VALIDATION_LIST_HOST'));
      assert.equal(rules(target).dataValidationCollections.x14,undefined);
      assert.equal(rules(target).dataValidationCollections.base.actualCount,2);
    },'converted '+i);
  }
  for(const raw of [make(original,' edited="1"'),make(original,'',' disablePrompts="1"')]){
    const doc=start(t,raw),before=doc.ast();
    const validationId=rules(doc).dataValidations.find(rule=>rule.uid===guid).id;
    for(const source of ['base','x14']){
      assert.throws(()=>doc.apply({...command,validationId,source}),/reference flags|prompt settings/);
      assert.equal(doc.ast(),before);assert.equal(hash(doc.serialize()),hash(raw));
    }
  }
  const explicit=start(t,make(original,'',' disablePrompts="1" xWindow="10"'));
  const validationId=rules(explicit).dataValidations.find(rule=>rule.uid===guid).id;
  explicit.apply({...command,validationId,collection:{disablePrompts:false,xWindow:null}});
  for(const mode of ['incremental','full']){
    const reread=start(t,explicit.compile({mode}).bytes),target=rules(reread);
    assert.equal(target.dataValidationCollections.base.disablePrompts,false);
    assert.equal(target.dataValidationCollections.base.explicitXWindow,false);
    assert.equal(target.dataValidations.find(rule=>rule.uid===guid).source,'base');
  }
  const doc=start(t,source(93));
  doc.apply({...command,listText:'$A$2:$A$3',ranges:['Y5'],referenceState:{adjust:true}});
  const r=rules(doc).dataValidations.find(item=>item.ranges[0]==='Y5');
  assert.equal(r.source,'x14');assert.equal(r.formula1,'$A$2:$A$3');
  assert.equal(r.referenceState.adjust,true);assert.equal(r.listText,undefined);
});

test('S-G066 quoted items with commas and escaped quotation marks',t=>{
  const doc=start(t,source(93));
  const listText='"Green, blue","Two ""quoted""","Plain"';
  doc.apply({kind:'sheet.setDataValidation',sheetId:first,source:'x14',type:'list',ranges:['Y1:Y3'],listText,showErrorMessage:true});
  round(doc,target=>{
    const model=rules(target).dataValidations.find(item=>item.listText);
    assert.equal(model.listText,listText);
    const warnings=target.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'diagnostics',sheetId:first}}).xlsx.items;
    assert.equal(model.source,'base');
    assert.ok(!warnings.some(w=>w.code==='XLSX_VALIDATION_LIST_HOST'));
    assert.match(text(unzipSync(target.serialize())[page]),/AlternateContent/);
    assert.deepEqual(target.readWorkbookView({view:'validationOptions',sheet:first,cell:'Y1'}).options,
      ['Green, blue','Two "quoted"','Plain']);
  },'quoted');
  results.edits.push({listText,options:doc.readWorkbookView({view:'validationOptions',sheet:first,cell:'Y1'}).options});
  const id=rules(doc).dataValidations.find(item=>item.listText).id;
  const revised='"Green, blue","Two ""quoted""","One, ""Two""","_x0041_"';
  const command={kind:'sheet.setDataValidation',sheetId:first,source:'x14',type:'list',ranges:['Y1:Y3'],
    validationId:id,listText:revised,showErrorMessage:true};
  doc.apply(command);
  assert.ok(doc.undo());
  assert.equal(rules(doc).dataValidations.find(rule=>rule.id===id).listText,listText);
  assert.ok(doc.redo());
  assert.equal(rules(doc).dataValidations.find(rule=>rule.id===id).listText,revised);
  const digest=hash(doc.serialize());
  assert.throws(()=>doc.apply({...command,listText:'"Lost,"end"'}),/quoted|validation/i);
  assert.equal(hash(doc.serialize()),digest);
  round(doc,target=>{
    assert.equal(rules(target).dataValidations.filter(i=>i.listText).length,1);
    assert.equal(rules(target).dataValidations.find(i=>i.listText).id,id);
    assert.deepEqual(target.readWorkbookView({view:'validationOptions',sheet:first,cell:'Y1'}).options,
      ['Green, blue','Two "quoted"','One, "Two"','_x0041_']);
    assert.ok(text(unzipSync(target.serialize())[page]).includes('_x005F_x0041_'));
  },'revised');
  results.edits.push({revised,options:doc.readWorkbookView({view:'validationOptions',sheet:first,cell:'Y1'}).options});
});



test('S-G003/007 source insertion retargets the cross-sheet formula and retains the dropdown scope',t=>{
  const doc=start(t,source(30));
  const data=doc.ast().workbook.sheets.find(s=>s.name==='Inspection codes');
  doc.apply(insert(4,1,data.id));
  round(doc,target=>{
    const rule=rules(target).dataValidations.find(i=>i.source==='x14');
    assert.equal(rule.formula1,"'Inspection codes'!$B$5:$B$8");
    assert.deepEqual(rule.ranges,['L11:L12']);
  },'external-validation');
  results.edits.push(extension(doc).find(i=>i.kind==='dataValidations'));
});

test('S-G028 orphan data-bar extension stays inert and a priority takes precedence over id',t=>{
  for(const [label,replace] of [['orphan','id="{01234567-ABCD-4321-8888-ABCDEF012345}"'],['no-id',''],['own-priority','priority="12" id="'+guid+'"']]){
    const pkg=change(unzipSync(source(93)),'id="'+guid+'"',replace);
    const doc=start(t,zipSync(pkg));
    doc.apply({kind:'sheet.setTypedCell',sheetId:first,cell:'Z31',content:{kind:'number',value:17}});
    round(doc,target=>{
      assert.ok(!rules(target).conditionalFormattingRules.some(r=>r.linkedDataBarId));
      const ext=extension(target).find(i=>i.kind==='conditionalFormattings');
      assert.equal(ext.rules[0].link,label==='own-priority'?'standalone':'ignored');
    },label);
  }
});

test('S-G003-008/028/066 reject broken host and reference state, preserve invalid edit atomicity',t=>{
  function reject(label,pkg,checkXsd=false){
    assert.throws(()=>validate(new Map(Object.entries(pkg))),err=>{
      assert.match(err.message,/worksheet extension|conditional|data validation|dataValidation|dataValidations|sparkline|reference|XLSX/i,label);
      results.rejected.push({label,reason:err.message});
      return true;
    },label);
    if(checkXsd)schemaInput.push([label,text(pkg[page]),false]);
  }
  for(const [label,from,to,xsd] of [
    ['wrong cf extension URI',cfUri,'urn:invalid'],
    ['wrong validation URI',dvUri,'urn:invalid'],
    ['wrong marker URI',marker,'urn:invalid'],
    ['malformed x14:id',guid,'invalid',true],
    ['malformed rule id','id="'+guid+'"','id="invalid"',true],
    ['repeated priority','id="'+guid+'"','priority="1" id="'+guid+'"'],
    ['negative priority','id="'+guid+'"','priority="-2" id="'+guid+'"'],
    ['empty conditional group',/<x14:conditionalFormatting>.*?<\/x14:conditionalFormatting>/su,'',true],
    ['too many cfRule formulas','<x14:dataBar ','<xm:f>1</xm:f>'.repeat(4)+'<x14:dataBar ',true],
    ['duplicate scope','<xm:sqref>A2:A5','<xm:sqref>A2</xm:sqref><xm:sqref>A2:A5',true],
    ['empty reference','<xm:sqref>A2:A5','<xm:sqref>'],
    ['adjusted without permission','<xm:sqref>A2:A5','<xm:sqref adjusted="1">A2:A5'],
    ['bad reference boolean','<xm:sqref>A2:A5','<xm:sqref adjusted="maybe">A2:A5',true],
    ['validation outside grid','<xm:sqref>C2:C5','<xm:sqref>C2:XFE4'],
    ['missing scope','<xm:sqref>C2:C5</xm:sqref>','',true],
    ['invalid count','<x14:dataValidations count="1"','<x14:dataValidations count="2"'],
    ['duplicate xm:f','<xm:f>0</xm:f>','<xm:f>0</xm:f><xm:f>1</xm:f>',true],
    ['empty xm:f','<xm:f>200</xm:f>','<xm:f/>'],
    ['formula with equals sign','<xm:f>200','<xm:f>=200'],
    ['nested formula XML','<xm:f>200','<xm:f><xm:f>200</xm:f>',true],
  ])reject(label,change(unzipSync(source(93)),from,to),xsd);
  for(const [label,tag,xsd]of [
    ['adjusted ref without adjust','<xm:ref adjusted="1">B3</xm:ref>'],
    ['sequence in ref','<xm:ref>B3 C3</xm:ref>'],
    ['split ref','<xm:ref split="1">B3</xm:ref>',true],
    ['invalid boolean','<xm:ref edited="yes">B3</xm:ref>',true],
    ['reversed ref','<xm:ref>B5:B3</xm:ref>'],
  ])reject(label,change(unzipSync(source(93)),/<x:ext uri="\{78C0D931-/u,
    `<x:ext uri="urn:local:ref" xmlns:xm="${xm}">${tag}</x:ext>$&`),xsd);
  for(const [label,from,to,xsd]of [
    ['multi-cell sparkline target','>H15<','>H15:H16<'],
    ['duplicate sparkline target','>H15<','>H16<'],
    ['absent sparkline target','<xm:sqref>H15</xm:sqref>','',true],
    ['invalid sparkline reference state','<xm:sqref>H15','<xm:sqref adjusted="1">H15'],
    ['duplicate date formula','<x14:sparklines>','<xm:f>A1:A4</xm:f><x14:sparklines>',true],
    ['invalid stroke','lineWeight="1.5"','lineWeight="-1"'],
  ])reject(label,change(unzipSync(source(91)),from,to),xsd);
  const doc=start(t,source(93)),before=hash(doc.serialize());
  const list={kind:'sheet.setDataValidation',sheetId:first,source:'x14',type:'list',ranges:['Y3'],listText:'"One","Two"'};
  for(const [label,change]of [
    ['unquoted base list',{source:'base',listText:'One,Two'}],['list and formula',{formula1:'$C$1'}],
    ['non-list quoted child',{type:'whole'}],['quoted item missing end',{listText:'"A,"B"'}],
    ['reference flags',{referenceState:{adjusted:true}}],
    ['moving flags',{referenceState:{adjust:true,adjusted:true}}],
    ['base with flags',{source:'base',referenceState:{edited:true}}],
    ['unrelated prompts',{collection:{disablePrompts:true}}],
  ]){
    assert.throws(()=>doc.apply({...list,...change}),error=>{
      results.rejected.push({label,reason:error.message});
      return true;
    },label);
    assert.equal(hash(doc.serialize()),before);
  }
});

if(process.env.XLSX_TEST_CHROME)test('S-G066 browser loads and edits one choice without splitting quoted commas',async()=>{
  const {checkDialogs}=await import('./xlsx-sheet-dialog.mjs');
  await checkDialogs('sheet-validation',async function check(){
    try{
      let popup,command;
      const anchor=document.createElement('button');document.body.append(anchor);
      const app={language:'zh-CN',tr:key=>key==='confirm'?'确认':'取消',popups:{
        open:(_,node)=>{popup=node;document.body.append(node)},close:()=>popup.remove(),
      }};
      const rule={id:'sample',type:'list',source:'x14',ranges:['C1:C3'],listText:'"Green, blue","Two ""quoted""","Plain"'};
      tools.openSheetDataValidation(app,anchor,'workbook:sheet:1','C1:C3',rule,async item=>{command=item},()=>{},true);
      const choices=popup.querySelectorAll('.sheet-quick-option');
      if(choices.length!==3||choices[0].textContent!=='Green, blue'||choices[1].textContent!=='Two "quoted"')throw Error('lost choice');
      choices[2].click();
      popup.querySelector('.sheet-quick-toolbar button:last-child').click();
      const input=choices[2].querySelector('input');
      if(input.value!=='Plain')throw Error('wrong selection');
      input.value='One, "Two"';
      input.dispatchEvent(new Event('input',{bubbles:true}));
      input.dispatchEvent(new KeyboardEvent('keydown',{key:'Enter',bubbles:true,cancelable:true}));
      popup.querySelector('[type="submit"]').click();await Promise.resolve();
      if(command?.source!=='base'||command.listText!=='"Green, blue","Two ""quoted""","One, ""Two"""'||command.formula1!==undefined)
        throw Error('replaced quoted source '+JSON.stringify(command));
      document.body.innerText='UI_OK';
    }catch(error){document.body.innerText='UI_ERROR '+error.stack}
  });
  results.browser={widths:[360,1200],edited:true};
});


const base=process.env.MOKREW_XLSX_SCHEMA_ROOT;
if(base)test('S-G003-008/028/066 MS-XLSX 5.1, 5.4 and 5.6 declarations with public SpreadsheetML dependencies',()=>{
  const code=String.raw`
import sys,re,hashlib,json,collections
from lxml import etree as et
from pathlib import Path
base=Path(sys.argv[1])
data=(base/'ms-xlsx.txt').read_bytes()
ms=data.decode('utf-8')
assert '[MS-XLSX] - v20261118' in ms
ms=re.sub(r'\f\d+ / 437\s+\[MS-XLSX\] - v20261118\s+Excel .*?Release: November 18, 2026\s+', '',ms,flags=re.S)
prefix='http://schemas.microsoft.com/office/'
x='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
xm=prefix+'excel/2006/main'
x14=prefix+'spreadsheetml/2009/9/main'
x12=prefix+'spreadsheetml/2011/1/ac'
xr=prefix+'spreadsheetml/2014/revision'
xr2=prefix+'spreadsheetml/2015/revision2'
def section(name):
 return re.search(r'<xsd:schema\b[^>]*targetNamespace="'+re.escape(name)+r'"[^>]*>.*?</xsd:schema>',ms,re.S).group()
xs='http://www.w3.org/2001/XMLSchema'
legacy=et.parse(str(base/'schema4'/'sml.xsd')).getroot()
for item in et.parse(str(base/'schema4'/'shared-commonSimpleTypes.xsd')).getroot():
 if item.get('name') in ('ST_Xstring','ST_Guid'):legacy.append(item)
parts={'urn:sml':et.tostring(legacy)}
for ns in (xr,xr2,xm,x12):
 body=section(ns)
 if ns in (xr,xr2):
  body=body[:body.index('>')+1]+re.search(r'<xsd:import namespace="'+x+'".*?/>',body,re.S).group()+re.search(r'<xsd:attribute name="uid".*?/>',body,re.S).group()+'</xsd:schema>'
 parts[ns]=body.replace('xlbasictypes.xsd','urn:sml').replace('orel.xsd','shared-relationshipReference.xsd').encode()
class Resolver(et.Resolver):
 def resolve(self,url,public,ctx):
  if url not in parts:
   local=base/'schema4'/Path(url).name
   assert local.suffix=='.xsd' and local.is_file(),url
   parts[url]=local.read_bytes()
  return self.resolve_string(parts[url],ctx)
parser=et.XMLParser(resolve_entities=False,no_network=True)
parser.resolvers.add(Resolver())
# Collect only declarations reachable from these four global x14 elements.
source=et.fromstring(section(x14).encode(),parser)
decls={node.get('name'):node for node in source if node.get('name')}
names={xm:['f','ref','sqref'],x14:['conditionalFormattings','dataValidations','sparklineGroups','id'],x12:['list']}
pending=list(names[x14])
keep=set()
while pending:
 k=pending.pop()
 if k in keep:continue
 keep.add(k)
 for child in decls[k].iter():
  for key in ('ref','base','type'):
   v=child.get(key)
   if v and ':' not in v:pending.append(v)
for node in list(source):
 if node.get('name') not in keep:source.remove(node)
for ns in (x,xm,xr,xr2,x12):
 source.insert(0,et.Element('{'+xs+'}import',namespace=ns,schemaLocation='urn:sml' if ns==x else ns))
raw=et.tostring(source)
validator=et.XMLSchema(et.fromstring(raw,parser))
stats=collections.Counter()
original=collections.Counter()
failures=[]
unresolved=[]
# This supplied file deliberately exercises an already nonconforming host.
# Keep its specific schema refusal observable on import and both save modes.
legacy='xlsx-d2-quoted-ext-20261218-085230.xlsx'
legacyHost={label+' xl/worksheets/sheet1.xml' for label in ('original '+legacy,legacy+' incremental',legacy+' full')}
for label,saved,ok in json.load(sys.stdin):
 root=et.fromstring(saved.encode(),parser)
 caught=False
 for ns,group in names.items():
  for key in group:
   for item in root.iter('{'+ns+'}'+key):
    if validator.validate(item):
     if ok and label.startswith('original '):original[key]+=1
     elif ok:stats[key]+=1
    elif ok and (label.startswith('retained legacy ') or label in legacyHost) and key=='dataValidations' and item.find('.//{'+x12+'}list') is not None:
     assert len(validator.error_log)==1 and x12 in validator.error_log[0].message
     unresolved.append([label,validator.error_log[0].message])
    elif ok:raise AssertionError((label,key,validator.error_log))
    else:caught=True
 if not ok:
  assert caught,label
  failures.append(label)
print(json.dumps({'original':original,'passed':stats,'rejected':failures,'x12ListHost':unresolved,'sourceSha256':hashlib.sha256(data).hexdigest(),
 'schemaSha256':hashlib.sha256(raw+b''.join(parts.values())).hexdigest()}))
`;
  const result=spawnSync(python,['-c',code,base],{encoding:'utf8',input:JSON.stringify(schemaInput),maxBuffer:16*1024*1024});
  assert.equal(result.status,0,result.stderr);
  results.xsd=JSON.parse(result.stdout);
  const labels=results.xsd.x12ListHost.map(([label])=>label);
  assert.equal(labels.filter(label=>label.startsWith('retained legacy ')).length,4);
  const ext='xlsx-d2-quoted-ext-20261218-085230.xlsx';
  assert.deepEqual(labels.filter(label=>!label.startsWith('retained legacy ')),
    ['original '+ext,ext+' incremental',ext+' full'].map(label=>label+' xl/worksheets/sheet1.xml'));
  assert.equal(results.xsd.original.list,2);
  assert.equal(results.xsd.passed.list,16);
  assert.equal(results.xsd.passed.ref,4);
  assert.equal(results.xsd.rejected.length,13);
});
