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
import {createHash} from 'node:crypto';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {test,after} from 'node:test';
import {strFromU8 as text,strToU8 as xml,unzipSync,zipSync} from 'fflate';

import { createXlsxDocumentSession as open, xlsxReference } from '../xlsx-session.mjs';
import { documentCheck } from '../document-check.mjs';

const {fixtures:root, output}=documentCheck('xlsx', 'control-properties');
const refs=xlsxReference('controls');
const reportFile=join(output, 'report.json');
const fixture='xlsx-107-native-form-controls.xlsx',source=readFileSync(join(root,fixture));
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const report={source:{fixture,sha256:sha(source)},references:[],variants:[]};
after(()=>{writeFileSync(reportFile,JSON.stringify(report,null,2)+'\n')});
const page='xl/worksheets/sheet1.xml',links='xl/worksheets/_rels/sheet1.xml.rels',types='[Content_Types].xml';
const property='xl/ctrlProps/ctrlProp.xml',sheet='workbook:sheet:1';
const office='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const x14='http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
const workbook=(t,bytes)=>{const b=open(fixture,bytes,{preview:false});t.after(()=>b.close());return b};
const model=b=>b.ast().worksheets.get(sheet);
const controls=b=>model(b).drawings.map(d=>d.control).filter(Boolean);
const control=(b,index=0)=>controls(b)[index];
const apply=(b,kind,args)=>b.apply({kind:'sheet.'+kind,sheetId:sheet,...args});
const agent=b=>b.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'objects',sheetId:sheet,limit:100}}).xlsx.items;
const cell=b=>model(b).cells.find(c=>c.reference==='N20')?.content?.value;
const unrelated=b=>apply(b,'setTypedCell',{cell:'N20',content:{kind:'number',value:314}});
const mutate=(parts,path,from,to)=>{
  const before=text(parts[path]),after=before.replace(from,to);
  assert.notEqual(before,after,path+' '+from);
  parts[path]=xml(after);
};
function round(b,verify,guard=[]){
  verify(b);
  for(const mode of ['incremental','full']){
    const bytes=b.compile({mode}).bytes;
    const parts=unzipSync(bytes);
    for(const [path,before] of guard){
      const digest=value=>mode==='incremental'?sha(value):sha(text(value).replaceAll('\r\n','\n'));
      assert.equal(digest(parts[path]),digest(before),mode+' '+path);
    }
    const doc=open(fixture,bytes,{preview:false});
    try{verify(doc)}finally{doc.close()}
  }
}
const repositories={
  lo:'https://raw.githubusercontent.com/LibreOffice/core/master/sc/qa/unit/data/xlsx/',
  closed:'https://raw.githubusercontent.com/ClosedXML/ClosedXML/develop/ClosedXML.Tests/Resource/Other/Shapes/',
};
for(const [repo,file,blob,expected] of [
  ['lo','button-form-control','c5e9fe65a2453a7c2465c168f112b0613e1f8e1e',['button']],
  ['lo','checkbox-form-control-align','e2acf07b00b7655cfd14686390a7a3b78dccadfa',['checkbox','checkbox']],
  ['lo','checkbox-form-control-font','0a94ded90322ff635f6896bfa6cf6133771fb420',['checkbox','checkbox']],
  ['lo','checkbox-form-control','ad761a573aae9651a04ac52c51e22aca2dce5bb3',['checkbox']],
  ['lo','singlecontrol','513c05bd3c13d179bc20fbbd58b6f24f6a3f8071',['checkbox']],
  ['closed','sheet-with-form-controls-input','7bdad3a3dcffd6f579b8f5efe2fe616448dcc6d8',['radio','radio','group']],
  ['closed','sheet-with-form-controls-output','3973ed3f563f62b80b1db05c8376d540f6c7fcfa',['radio','radio','group']],
])test('S-M01 public sample '+file,t=>{
  const data=readFileSync(join(refs,file+'.xlsx'));
  assert.equal(createHash('sha1').update('blob '+data.length+'\0').update(data).digest('hex'),blob);
  const pkg=unzipSync(data);
  const b=workbook(t,data);
  assert.equal(model(b).opaqueSource,undefined,JSON.stringify(b.ast().parseDiagnostics));
  assert.deepEqual(controls(b).map(c=>c.kind),expected);
  const list=controls(b).map(({id,kind,checked,relationshipId,propertyPartPath})=>({
    id,kind,checked,relationshipId,propertyPartPath,propertySha256:sha(pkg[propertyPartPath]),
  }));
  assert.ok(list.every(i=>text(pkg[links]).includes(i.relationshipId)));
  const verify=doc=>{
    assert.deepEqual(controls(doc).map(c=>c.kind),expected);
    assert.deepEqual(agent(doc).filter(d=>d.control).map(d=>d.control.propertyPartPath),list.map(c=>c.propertyPartPath));
    assert.deepEqual(controls(doc).map(c=>c.checked),list.map(c=>c.checked));
    assert.equal(cell(doc),314);
  };
  if(expected[0]==='button'){
    assert.equal(control(b).readOnly,true);
    assert.throws(()=>apply(b,'setFormControlProperties',{controlId:control(b).id,name:'disabled'}),/宏/u);
  }
  if(expected[0]==='radio')assert.equal(control(b).firstButton,true);
  unrelated(b);
  round(b,verify,[links,...list.map(c=>c.propertyPartPath)].map(path=>[path,pkg[path]]));
  if(expected[0]==='checkbox'){
    const {id,checked}=control(b);
    apply(b,'setFormCheckboxState',{controlId:id,checked:!checked});
    assert.ok(b.undo());verify(b);assert.ok(b.redo());
    round(b,doc=>{
      assert.equal(control(doc).checked,!checked);
      assert.equal(cell(doc),314);
      assert.deepEqual(controls(doc).slice(1).map(c=>c.checked),list.slice(1).map(c=>c.checked));
    });
  }
  report.references.push({file:file+'.xlsx',source:repositories[repo]+file+'.xlsx',gitBlob:blob,sha256:sha(data),controls:list});
});

const bases=new Map();
function make(kind='checkbox'){
  if(!bases.has(kind)){
    const b=open(fixture,source,{preview:false});
    try{
      apply(b,'addFormControl',{controlType:kind,name:'Source',cell:'B5'});
      bases.set(kind,b.serialize());
    }finally{b.close()}
  }
  return unzipSync(bases.get(kind));
}
const props=(pkg,fields,inside='')=>{pkg[property]=xml(`<formControlPr xmlns="${x14}" ${fields}>${inside}</formControlPr>`)};
const list='<itemLst><item val="First"/><item val="Second"/><item val="Third"/></itemLst>';
const good=(t,pkg)=>{const b=workbook(t,zipSync(pkg));assert.equal(model(b).opaqueSource,undefined,JSON.stringify(b.ast().parseDiagnostics));return b};

for(const [kind,fields,expected,items=''] of [
  ['checkbox','objectType="CheckBox" checked="Mixed" fmlaLink="$J$11"',{checked:false,mixed:true,linkedCell:'$J$11'}],
  ['radio','objectType="Radio" checked="Checked" firstButton="true"',{checked:true,firstButton:true}],
  ['combo','objectType="Drop" sel="0" val="2" dropLines="30000"',{value:0,scrollPosition:2,dropLines:30000},list],
  ['list','objectType="List" sel="2"',{value:2,items:['First','Second','Third'],selection:'single'},list],
  ['list','objectType="List" seltype="multi" multiSel="1,3" fmlaLink="J1"',{selectedIndices:[1,3],selection:'multi',readOnly:true,linkedCell:undefined,ignoredLinkedCell:'J1'},list],
  ['list','objectType="List" seltype="extended" sel="1" fmlaLink="J1"',{selection:'extended',readOnly:true,linkedCell:undefined},list],
  ['spin','objectType="Spin" max="30000" val="30000" inc="0"',{min:0,max:30000,step:0,value:30000}],
  ['scroll','objectType="Scroll" min="3" max="90" page="30000" horiz="true" val="3"',{min:3,max:90,step:1,value:3,page:30000,horizontal:true}],
  ['label','objectType="Label" fmlaTxbx="B5:C7"',{textCell:'$B$5',textSource:'B5:C7'}],
  ['group','objectType="GBox" fmlaGroup="$H$5"',{groupLink:'$H$5'}],
  ['editBox','objectType="EditBox" fmlaTxbx="B2:D3" editVal="integer" passwordEdit="1"',{textCell:'$B$2',readOnly:true}],
  ['dialog','objectType="Dialog"',{readOnly:true}],
  ['unspecified','',{readOnly:true}],
])test('S-M01 '+(fields||'objectType omitted'),t=>{
  const pkg=make(['editBox','dialog','unspecified'].includes(kind)?'label':kind);
  props(pkg,fields,items);
  const b=good(t,pkg);
  const verify=doc=>{
    const c=control(doc);
    assert.equal(c.kind,kind,JSON.stringify(c.resourceDiagnostic));
    assert.equal(c.propertyPartPath,property);
    assert.equal(c.relationshipId,'rIdFormControl');
    for(const [field,value] of Object.entries(expected))assert.deepEqual(c[field],value,field);
    const node=agent(doc).find(d=>d.control)?.control;
    assert.equal(node.kind,kind);
    assert.equal(node.propertyPartPath,property);
  };
  verify(b);
  if(control(b).selection==='multi'){
    assert.throws(()=>apply(b,'setFormControlValue',{controlId:control(b).id,value:2}),/只读/u);
    apply(b,'setTypedCell',{cell:'J1',content:{kind:'number',value:2}});
  }
  unrelated(b);
  round(b,verify,[[property,pkg[property]]]);
  report.variants.push({kind,fields,expected});
});

test('S-M01 numeric endpoints and zero step survive changes to the linked cell',t=>{
  const b=good(t,make('spin')),controlId=control(b).id;
  apply(b,'setFormControlProperties',{controlId,min:0,max:30000,value:30000,step:0});
  apply(b,'setFormControlLink',{controlId,linkedCell:'L20'});
  apply(b,'setTypedCell',{cell:'L20',content:{kind:'number',value:0}});
  for(const invalid of [{min:-1},{max:30001},{step:30001},{min:10,max:4}]){
    const before=sha(b.serialize());
    assert.throws(()=>apply(b,'setFormControlProperties',{controlId,...invalid}));
    assert.equal(sha(b.serialize()),before);
  }
  round(b,doc=>assert.deepEqual([control(doc).min,control(doc).max,control(doc).step,control(doc).value],[0,30000,0,0]));
});
test('S-M01 range takes priority and zero represents no selection',t=>{
  const pkg=make('list');
  props(pkg,'objectType="List" fmlaRange="K20:K21" sel="0"',list);
  const b=good(t,pkg),controlId=control(b).id;
  assert.deepEqual(control(b).items,['','']);
  apply(b,'setRange',{sheet,startCell:'K20',values:[['a'],['b']]});
  apply(b,'setFormControlLink',{controlId,linkedCell:'L20'});
  apply(b,'setFormControlValue',{controlId,value:2});
  apply(b,'setTypedCell',{cell:'L20',content:{kind:'number',value:0}});
  assert.throws(()=>apply(b,'setFormControlValue',{controlId,value:3}));
  round(b,doc=>{
    assert.deepEqual(control(doc).items,['a','b']);
    assert.equal(control(doc).value,0);
    assert.equal(control(doc).linkedCell,'$L$20');
  });
});
test('S-M01 nonconventional property path and shape-less record remain addressable',t=>{
  const pkg=make();
  const path='xl/native-controls/current.xml';
  pkg[path]=pkg[property];delete pkg[property];
  mutate(pkg,types,property,path);
  mutate(pkg,links,'../ctrlProps/ctrlProp.xml','../native-controls/current.xml');
  mutate(pkg,page,/<(?:\w+:)?drawing [^>]+\/>/u,'');
  mutate(pkg,links,/<Relationship [^>]*\/drawing"[^>]*\/>/u,'');
  mutate(pkg,types,/<Override [^>]*\/xl\/drawings\/drawing1.xml"[^>]*\/>/u,'');
  delete pkg['xl/drawings/drawing1.xml'];
  const b=good(t,pkg);
  const controlId=agent(b).find(d=>d.kind==='control').control.id;
  assert.throws(()=>apply(b,'setFormCheckboxState',{controlId,checked:true}),/读取/u);
  unrelated(b);
  round(b,doc=>{
    const node=agent(doc).find(d=>d.kind==='control');
    assert.ok(node);
    assert.equal(node.control.propertyPartPath,path);
    const detail=doc.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'object',sheetId:sheet,query:node.id}}).xlsx;
    assert.equal(detail.control.relationshipId,'rIdFormControl');
    assert.equal(detail.control.readOnly,true);
  },[[path,pkg[path]]]);
});

for(const overlap of [false,true])test(overlap
    ? 'S-M01 an explicit group formula takes priority over another enclosing box'
    : 'S-M01 a unique enclosing group overrides the radio link without writing either cell',t=>{
  const source=good(t,make('group'));
  apply(source,'addFormControl',{name:'Option',controlType:'radio',cell:'B6'});
  if(overlap)apply(source,'addFormControl',{name:'Overlay',controlType:'group',cell:'B6'});
  const pkg=unzipSync(source.serialize());
  const other=control(source,1).propertyPartPath;
  props(pkg,'objectType="GBox" fmlaGroup="$M$2"');
  mutate(pkg,other,'objectType="Radio"','objectType="Radio" fmlaLink="$M$3"');
  const b=good(t,pkg),controlId=control(b,1).id;
  assert.throws(()=>apply(b,'setFormControlValue',{controlId,checked:true}),/组/u);
  unrelated(b);
  round(b,doc=>{
    const radio=control(doc,1);
    assert.equal(radio.groupControlId,control(doc).id);
    assert.equal(radio.linkedCell,'$M$2');
    assert.equal(radio.ignoredLinkedCell,'$M$3');
    assert.equal(radio.readOnly,true);
  },[[property,pkg[property]],[other,pkg[other]]]);
});

for(const [name,kind,fields,children=''] of [
  ['invalid state','checkbox','objectType="CheckBox" checked="Maybe"'],
  ['broken cell link','checkbox','objectType="CheckBox" fmlaLink="SUM(A1)"'],
  ['multiple return cells','checkbox','objectType="CheckBox" fmlaLink="B2:B3"'],
  ['negative minimum','spin','objectType="Spin" min="-1"'],
  ['maximum overflow','scroll','objectType="Scroll" max="30001"'],
  ['step overflow','scroll','objectType="Scroll" inc="30001"'],
  ['page overflow','scroll','objectType="Scroll" page="30001"'],
  ['position out of range','spin','objectType="Spin" min="3" max="90" val="2"'],
  ['inverted range','spin','objectType="Spin" min="30" max="8"'],
  ['dropdown height','combo','objectType="Drop" dropLines="30001"'],
  ['unsigned overflow','list','objectType="List" val="4294967296"'],
  ['unknown selection mode','list','objectType="List" seltype="plural"'],
  ['multiple values on single','list','objectType="List" multiSel="1,2"',list],
  ['zero in one-based list','list','objectType="List" seltype="multi" multiSel="0,1"',list],
  ['missing list item','list','objectType="List" sel="4"',list],
  ['missing item value','list','objectType="List" sel="1"','<itemLst><item/></itemLst>'],
  ['foreign cache item','list','objectType="List" sel="1"','<extLst><itemLst><item val="fake"/></itemLst></extLst>'],
  ['bad boolean','radio','objectType="Radio" firstButton="enabled"'],
])test('S-M01 isolates '+name,t=>{
  const pkg=make(kind);
  props(pkg,fields,children);
  const b=good(t,pkg),invalid=control(b);
  assert.equal(invalid.resourceDiagnostic?.code,'XLSX_CONTROL_PROPERTY');
  assert.equal(invalid.readOnly,true);
  assert.equal(invalid.linkedCell,undefined);
  assert.equal(agent(b).find(d=>d.control).control.resourceDiagnostic.partPath,property);
  const before=sha(b.serialize());
  assert.throws(()=>apply(b,'setFormControlProperties',{controlId:invalid.id,name:'Invalid'}));
  assert.equal(sha(b.serialize()),before);
  report.variants.push({invalid:name,reason:invalid.resourceDiagnostic.message});
});
for(const [name,path,from,to] of [
  ['incorrect content type',types,'vnd.ms-excel.controlproperties+xml','vnd.ms-office.chartex+xml'],
  ['different vocabulary',property,x14,'urn:unrelated'],
  ['different root',property,'formControlPr','anotherRoot'],
])test('S-M01 preserves opaque properties for '+name,t=>{
  const pkg=make();
  mutate(pkg,path,from,to);
  const b=good(t,pkg);
  assert.equal(control(b).resourceDiagnostic?.code,'XLSX_CONTROL_PROPERTY');
  unrelated(b);
  round(b,doc=>assert.equal(control(doc).readOnly,true),[[property,pkg[property]]]);
});
for(const [name,mutator] of [
  ['unbound relationship',pkg=>mutate(pkg,page,/<(?:\w+:)?controls>.*?<\/(?:\w+:)?controls>/su,'')],
  ['missing target',pkg=>{delete pkg[property]}],
  ['wrong relationship',pkg=>mutate(pkg,links,'/ctrlProp"','/image"')],
  ['external target',pkg=>mutate(pkg,links,'Target="../ctrlProps/ctrlProp.xml"','TargetMode="External" Target="https://example.invalid/control.xml"')],
  ['control persistence and properties',pkg=>{
    mutate(pkg,links,'</Relationships>',`<Relationship Id="persistence" Type="${office}/control" Target="../ctrlProps/ctrlProp.xml"/></Relationships>`);
    mutate(pkg,page,'controlPr ','controlPr r:id="persistence" ');
  }],
])test('S-M01 rejects '+name,t=>{
  const pkg=make();
  mutator(pkg);
  const bytes=zipSync(pkg),b=workbook(t,bytes);
  assert.equal(model(b).opaqueSource,true);
  const diagnostics=b.ast().parseDiagnostics;
  assert.ok(diagnostics.some(d=>d.partPath===page&&/control relationship|ctrlProp/u.test(d.message)),JSON.stringify(diagnostics));
  assert.equal(sha(b.serialize()),sha(bytes));
  report.variants.push({invalid:name,reason:diagnostics[0].message});
});

for(const kind of ['checkbox','radio']) test('Native '+kind+' writes worksheet endpoints and clears the default state on deselection',t=>{
  const b=workbook(t,source);
  apply(b,'addFormControl',{controlType:kind,name:'Coverage',cell:'B5'});
  const {id:controlId,propertyPartPath}=control(b);
  const drawingId=model(b).drawings.find(d=>d.control?.id===controlId).id;
  const check=(doc,checked)=>{
    const item=control(doc);
    assert.equal(item.checked,checked);
    assert.equal(item.mixed,false);
    const parts=unzipSync(doc.serialize());
    const sheetXml=text(parts[page]);
    const prefix=sheetXml.match(/<((?:\w+:)?)worksheet\b/u)[1];
    const from=sheetXml.indexOf('<'+prefix+'controlPr');
    const end=sheetXml.indexOf('</'+prefix+'controlPr>',from);
    assert.ok(from>=0 && end>from);
    const host=sheetXml.slice(from,end);
    for(const tag of ['from','to'])assert.ok(host.includes('<'+prefix+tag+'>'),host);
    assert.equal([...host.matchAll(/<xdr:(?:col|colOff|row|rowOff)>/gu)].length,8);
    assert.equal(text(parts[propertyPartPath]).match(/\bchecked="([^"]+)"/u)?.[1],checked?'Checked':undefined);
  };
  check(b,false);
  const set=checked=>apply(b,'setFormControlValue',{controlId,checked});
  set(true);
  check(b,true);
  const from={column:4,row:7,columnOffset:9,rowOffset:4};
  const to={column:6,row:8,columnOffset:40,rowOffset:8};
  apply(b,'setDrawingAnchor',{drawingId,anchor:{kind:'twoCell',from,to}});
  set(false);
  round(b,doc=>{
    check(doc,false);
    const anchor=control(doc).anchor;
    for(const [stored,point] of [[anchor.from,from],[anchor.to,to]]){
      assert.deepEqual(stored,{column:point.column-1,row:point.row-1,
        columnOffset:point.columnOffset*9525,rowOffset:point.rowOffset*9525});
    }
  });
});

test('A single VML host type serves the native controls without taking ownership of the note',t=>{
  const b=workbook(t,source);
  apply(b,'addFormControl',{controlType:'group',name:'Group',cell:'B5'});
  apply(b,'addFormControl',{controlType:'radio',name:'Choice',cell:'B6'});
  apply(b,'addFormControl',{controlType:'checkbox',name:'Enabled',cell:'H10'});
  const path=Object.keys(unzipSync(source)).find(path=>path.endsWith('.vml'));
  const note=text(unzipSync(source)[path]).match(/<v:shape\s[\s\S]*?<\/v:shape>/u)[0];
  round(b,doc=>{
    const legacy=text(unzipSync(doc.serialize())[path]);
    assert.ok(legacy.includes(note));
    const list=[...legacy.matchAll(/<v:shapetype\b[^>]*\sid="_x0000_t201"[^>]*>/gu)];
    assert.equal(list.length,1);
    assert.match(list[0][0],/\w+:spt="201"/u);
    const host=legacy.slice(legacy.indexOf(list[0][0])).split('</v:shapetype>')[0];
    assert.match(host,/\w+:extrusionok="f"/u);
    assert.match(host,/\w+:connecttype="rect"/u);
    assert.match(host,/<\w+:lock\b[^>]*shapetype="t"/u);
    for(const c of controls(doc)){
      const shape=[...legacy.matchAll(/<v:shape\s[^>]*>/gu)].find(([tag])=>tag.includes('id="_x0000_s'+c.id+'"'));
      assert.ok(shape && shape[0].includes('type="#_x0000_t201"'));
    }
    assert.equal(controls(doc).length,3);
    const [legend,option,checkbox]=model(doc).drawings.filter(d=>d.control);
    assert.equal(legend.tree.valign,'t');
    assert.equal(option.tree.valign,'ctr');
    assert.equal(checkbox.tree.valign,'ctr');
    const parts=unzipSync(doc.serialize());
    const drawing=text(parts['xl/drawings/drawing1.xml']);
    assert.equal((drawing.match(/<a:pPr algn="l"/gu)??[]).length,3);
    assert.doesNotMatch(legacy.match(/<x:ClientData ObjectType="GBox".*?<\/x:ClientData>/su)[0],/TextVAlign/u);
  });
});

test('Hidden control choices require exact edges or an independently positioned fixed-size host',t=>{
  const drawing='xl/drawings/drawing1.xml';
  const vml=Object.keys(make('combo')).find(path=>path.endsWith('.vml'));
  const marker=(col,x,row,y)=>'<xdr:col>'+col+'</xdr:col><xdr:colOff>'+x+'</xdr:colOff><xdr:row>'+row+'</xdr:row><xdr:rowOff>'+y+'</xdr:rowOff>';
  const original=marker(3,0,5,0);
  const choice='<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="a14">';
  // Row 6 has a custom height of 27 points. Column D is 16 digits wide
  // (112 px on the intrinsic sheet grid). B5 starts at 84 pt on both axes.
  function makeEdge(vertical,extra=0) {
    const parts=make('combo');
    const host=vertical?marker(3,0,5,342900+extra):marker(3,1066800+extra,5,0);
    const next=vertical?marker(3,0,6,0):marker(4,0,5,0);
    mutate(parts,page,original,host);
    mutate(parts,drawing,/<xdr:twoCellAnchor>.*?<\/xdr:twoCellAnchor>/su,s=>choice+
      s.replace('<xdr:twoCellAnchor>','<xdr:twoCellAnchor editAs="oneCell">').replace(original,next)
        .replace('<xdr:cNvPr ','<xdr:cNvPr hidden="1" ')+'</mc:Choice><mc:Fallback/></mc:AlternateContent>');
    const pos=vertical?'3, 0, 5, '+(27+extra/12700):'3, '+(84+extra/12700)+', 5, 0';
    mutate(parts,vml,'1, 0, 4, 0, 3, 0, 5, 0','1, 0, 4, 0, '+pos);
    mutate(parts,vml,'position:absolute;width:100pt;height:15pt','position:absolute;margin-left:84pt;margin-top:84pt;'+
      (vertical?'width:168pt;height:54pt':'width:252pt;height:27pt'));
    return parts;
  }
  const shape=b=>model(b).drawings.find(d=>d.control);
  for(const vertical of [true,false]){
    for(const excess of [0,12700]){
      const parts=makeEdge(vertical,excess), b=good(t,parts);
      const before=control(b).anchor;
      assert.equal(shape(b).hidden,false);
      apply(b,'setFormControlValue',{controlId:control(b).id,value:2});
      assert.ok(b.undo());assert.equal(control(b).value,1);assert.ok(b.redo());
      round(b,doc=>{
        assert.equal(shape(doc).tree.hidden,true);assert.equal(shape(doc).hidden,false);
        assert.equal(control(doc).value,2);assert.deepEqual(control(doc).anchor,before);
      },[[drawing,parts[drawing]]]);
    }
    for(const delta of [-1,1])assert.equal(shape(good(t,makeEdge(vertical,delta))).hidden,true);
  }
  const reject=(path,from,to,vertical=true,excess=12700)=>{
    const p=makeEdge(vertical,excess);mutate(p,path,from,to);
    const b=good(t,p);
    assert.equal(shape(b).tree.hidden,true);assert.equal(shape(b).hidden,true,String(from));
  };
  reject(vml,'height:54pt','height:53pt');
  reject(vml,'width:252pt','width:251pt',false);
  reject(vml,'margin-top:84pt;','');
  reject(vml,'3, 0, 5, 28','3, 0, 5, 27');
  reject(vml,'<x:Anchor>1, 0, 4, 0, 3, 0, 5, 28</x:Anchor>','');
  reject(vml,'ObjectType="Drop"','ObjectType="List"');
  reject(vml,'position:absolute;margin-left:84pt','position:absolute;visibility:hidden;margin-left:84pt');
  reject(vml,'<x:ClientData ObjectType="Drop">','<x:ClientData ObjectType="Drop"><x:FmlaMacro>unavailable</x:FmlaMacro>');
  reject(drawing,'editAs="oneCell"','editAs="twoCell"');
  reject(drawing,marker(3,0,6,0),marker(3,0,6,1));
  reject(drawing,marker(3,0,6,0),marker(3,0,7,0));
  reject(drawing,marker(1,0,4,0),marker(1,0,4,1));
  reject(page,'moveWithCells="1"','moveWithCells="1" sizeWithCells="1"');
  reject(page,'<x:row r="6" ht="27"','<x:row r="6" ht="28"',true,0);
  reject(page,'<x:row r="6" ht="27"','<x:row r="6" hidden="1" ht="27"',true,0);
  reject(page,'<x:col min="4" max="4" width="16"','<x:col min="4" max="4" width="15"',false,0);
  reject(page,'<x:col min="4" max="4" width="16" hidden="0"','<x:col min="4" max="4" width="16" hidden="1"',false,0);
});

function wrappedControl(fallback='',nested=true) {
  const shape='xl/drawings/drawing1.xml';
  const parts=make('list');
  const vml=Object.keys(parts).find(name=>name.endsWith('.vml'));
  const begin='<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">';
  const wrap=body=>begin+'<mc:Choice Requires="a14">'+body+'</mc:Choice><mc:Fallback/></mc:AlternateContent>';
  mutate(parts,shape,/<xdr:twoCellAnchor>.*?<\/xdr:twoCellAnchor>/su,
    node=>wrap(node.replace('<xdr:cNvPr ','<xdr:cNvPr hidden="1" ')));
  const host=node=>begin+'<mc:Choice xmlns:x14="'+x14+'" Requires="x14">'+node+'</mc:Choice>'+fallback+'</mc:AlternateContent>';
  if(nested)mutate(parts,page,/<x:control .*?<\/x:control>/su,host);
  mutate(parts,page,/<x:controls>.*?<\/x:controls>/su,host);
  return {parts,vml,shape};
}

test('Moving a form edits only its selected drawing and worksheet branches',t=>{
  const fallback='<mc:Fallback><x:controls/></mc:Fallback>';
  const {parts,vml,shape}=wrappedControl(fallback,false);
  const drawing=b=>model(b).drawings.find(d=>d.control);
  const from={column:4,row:7,columnOffset:7,rowOffset:2},to={column:6,row:9,columnOffset:3,rowOffset:6};
  const move=b=>apply(b,'setDrawingAnchor',{drawingId:drawing(b).id,anchor:{kind:'twoCell',from,to}});
  const b=good(t,parts);
  const original=drawing(b).anchor;
  assert.equal(drawing(b).hidden,false);
  move(b);
  assert.ok(b.undo());assert.deepEqual(drawing(b).anchor,original);
  assert.ok(b.redo());
  round(b,doc=>{
    const saved=unzipSync(doc.serialize()),item=drawing(doc);
    assert.deepEqual(item.anchor,{kind:'twoCell',from,to});
    assert.equal(item.hidden,false);assert.equal(item.tree.hidden,true);
    assert.equal(item.control.value,1);
    assert.deepEqual(item.control.anchor.from,{row:6,column:3,rowOffset:19050,columnOffset:66675});
    assert.deepEqual(item.control.anchor.to,{row:8,column:5,rowOffset:57150,columnOffset:28575});
    assert.ok(text(saved[page]).includes(fallback));
    assert.match(text(saved[shape]),/<mc:Choice Requires="a14"><xdr:twoCellAnchor>.*?<\/xdr:twoCellAnchor><\/mc:Choice><mc:Fallback\/>/su);
    assert.ok(text(saved[vml]).includes('<x:Anchor>3, 7, 6, 2, 5, 3, 8, 6</x:Anchor>'));
  },[[property,parts[property]]]);
  for(const [part,source,replacement]of [
    [vml,'position:absolute;width:100pt;height:15pt','position:absolute;visibility:hidden;width:100pt;height:15pt'],
    [shape,'<mc:Fallback/>','<mc:Fallback><xdr:sp/></mc:Fallback>'],
    [page,'<x:controlPr ','<x:controlPr disabled="1" '],
  ]){
    const variant={...parts};
    mutate(variant,part,source,replacement);
    const locked=good(t,variant);
    assert.ok(drawing(locked).hidden||control(locked).disabled,part);
    assert.throws(()=>move(locked),/隐藏或停用/,part);
    assert.deepEqual(drawing(locked).anchor,original);
  }
});

test('A control can be removed with its sole worksheet and drawing choices, never via a drawing command',t=>{
  const {parts,shape}=wrappedControl();
  const b=good(t,parts),drawing=model(b).drawings.find(d=>d.control);
  assert.equal(drawing.hidden,false);
  assert.throws(()=>apply(b,'deleteDrawing',{drawingId:drawing.id}));
  const remove=()=>apply(b,'deleteFormControl',{controlId:drawing.control.id});
  remove();assert.equal(controls(b).length,0);
  assert.ok(b.undo());assert.deepEqual(control(b),drawing.control);
  assert.ok(b.redo());
  round(b,doc=>{
    assert.equal(controls(doc).length,0);
    const saved=unzipSync(doc.serialize());
    assert.ok(!(shape in saved)&&!(property in saved));
    assert.doesNotMatch(text(saved[page]),/<x:controls[ >]|<mc:Choice[^>]*Requires="x14"/u);
    assert.doesNotMatch(text(saved[links]),/ctrlProp|relationships\/drawing"/u);
  });
});

test('A disabled display branch, additional payload or macro keeps the original control intact',t=>{
  const {parts,vml,shape}=wrappedControl();
  const reject=pkg=>{
    const b=good(t,pkg),before=b.serialize();
    assert.throws(()=>apply(b,'deleteFormControl',{controlId:control(b).id}),/兼容|隐藏|宏|旧式/u);
    assert.deepEqual(b.serialize(),before);
    assert.equal(controls(b).length,1);
  };
  for(const [part,from,to] of [
    [vml,'position:absolute;width:100pt;height:15pt','position:absolute;visibility:hidden;width:100pt;height:15pt'],
    [shape,'<mc:Fallback/>','<mc:Fallback><xdr:sp/></mc:Fallback>'],
    [shape,'<xdr:sp>','<xdr:sp macro="blocked">'],
    [page,'<x:controlPr ','<x:controlPr macro="blocked" '],
    [vml,'<x:ClientData ObjectType="List">','<x:ClientData ObjectType="List"><x:FmlaMacro>blocked</x:FmlaMacro>'],
    [page,'</x:control></mc:Choice>','</x:control></mc:Choice><mc:Fallback><x:extLst/></mc:Fallback>'],
  ]){
    const pkg={...parts};
    mutate(pkg,part,from,to);
    reject(pkg);
  }
  reject(wrappedControl('<mc:Fallback><x:controls/></mc:Fallback>',false).parts);
});

function twipFixture(){
  const drawing='xl/drawings/drawing1.xml';
  const parts=make('list');
  const vml=Object.keys(parts).find(name=>name.endsWith('.vml'));
  const offsets=(xml,values)=>xml.replace(/(<xdr:(?:col|row)Off>)0</gu,(_,open)=>open+values.shift()+'<');
  // B5:D9 on the 84pt x 27pt fixture grid. The two edges are offset
  // 1.25/2.25 and 3.75/4.25 points. Keep sub-twip drawing remainders.
  const markers=[15875,28575,47625,53975];
  mutate(parts,page,/<x:anchor moveWithCells="1">.*?<\/x:anchor>/su,
    xml=>offsets(xml,[...markers]).replace('moveWithCells="1"','moveWithCells="1" sizeWithCells="1"'));
  const frame='<a:xfrm><a:off x="1082675" y="1095375"/><a:ext cx="2165350" cy="1397000"/></a:xfrm>';
  const choice='<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="a14">';
  mutate(parts,drawing,/<xdr:twoCellAnchor>.*?<\/xdr:twoCellAnchor>/su,xml=>choice+
    offsets(xml,[15876,29199,47631,54609]).replace('<xdr:cNvPr ','<xdr:cNvPr hidden="1" ')
      .replace('<xdr:spPr>','<xdr:spPr>'+frame)+'</mc:Choice><mc:Fallback/></mc:AlternateContent>');
  mutate(parts,vml,'id="_x0000_s1026" type="#_x0000_t201"','id="Source" o:spid="_x0000_s1026" type="#_x0000_t201"');
  mutate(parts,vml,'1, 0, 4, 0, 3, 0, 8, 0','1, 1, 4, 2, 3, 3, 8, 4');
  mutate(parts,vml,'position:absolute;width:100pt;height:15pt',
    'position:absolute;left:0pt;top:0pt;margin-left:85.25pt;margin-top:86.25pt;width:170.5pt;height:110pt');
  return {parts,drawing,vml,frame};
}

test('A passive form with EMU drawing markers and twip sheet offsets needs matching visible hosts',t=>{
  const {parts,drawing,vml,frame}=twipFixture();
  const shape=b=>model(b).drawings.find(d=>d.control);
  const b=good(t,parts),initial=shape(b);
  assert.equal(initial.hidden,false);
  apply(b,'setFormControlValue',{controlId:control(b).id,value:2});
  assert.ok(b.undo());assert.equal(control(b).value,1);assert.ok(b.redo());
  round(b,doc=>{
    const d=shape(doc);
    assert.equal(d.hidden,false);assert.equal(d.tree.hidden,true);assert.equal(d.control.value,2);
    assert.deepEqual(d.control.anchor,initial.control.anchor);
    assert.deepEqual(d.anchorSource,initial.anchorSource);
  },[[drawing,parts[drawing]]]);
  const reject=(path,from,to)=>{
    const variant={...parts};mutate(variant,path,from,to);
    const hidden=shape(good(t,variant));
    assert.equal(hidden.tree.hidden,true);assert.equal(hidden.hidden,true,String(from));
  };
  reject(page,'>15875<','>15876<');
  reject(page,'sizeWithCells="1"','sizeWithCells="0"');
  reject(page,'moveWithCells="1"','moveWithCells="0"');
  reject(drawing,'<xdr:twoCellAnchor>','<xdr:twoCellAnchor editAs="oneCell">');
  reject(page,'>53975<','>53974<');
  reject(drawing,'>54609<','>54610<');
  reject(drawing,'>47631<','>47624<');
  // All four offsets identical except a single extra drawing EMU.
  reject(drawing,/>(29199|47631|54609)</gu,(_,v)=>'>'+({29199:28575,47631:47625,54609:53975})[v]+'<');
  reject(drawing,'<xdr:col>1<','<xdr:col>2<');
  reject(drawing,frame,'');
  reject(drawing,frame,frame+frame);
  reject(drawing,'cy="1397000"','cy="1397001"');
  reject(drawing,'<a:xfrm>','<a:xfrm flipV="1">');
  reject(vml,'1, 1, 4, 2, 3, 3, 8, 4','1, 1, 4, 2, 3, 3, 8, 5');
  reject(vml,'margin-top:86.25pt','margin-top:86.2pt');
  reject(vml,'left:0pt','left:1pt');
  reject(vml,'width:170.5pt','width:170.5pt;display:none');
  reject(vml,'o:spid="_x0000_s1026"','o:spid="_x0000_s1027"');
  reject(vml,'id="Source"','id="Unrelated"');
  const duplicate={...parts};
  mutate(duplicate,vml,'<v:shape id="Source"','<v:shape id="Other" o:spid="_x0000_s1026"/><v:shape id="Source"');
  const bytes=zipSync(duplicate),invalid=workbook(t,bytes);
  assert.equal(model(invalid).opaqueSource,true);
  assert.ok(invalid.ast().parseDiagnostics.some(d=>d.partPath===page&&/Duplicate XLSX VML shape id/u.test(d.message)));
  assert.equal(sha(invalid.serialize()),sha(bytes));
  reject(vml,'top:0pt','top:0pt;visibility:hidden');
  reject(drawing,'name="Source"','name="Other"');
  reject(vml,'ObjectType="List"','ObjectType="Drop"');
  reject(vml,'<x:ClientData ObjectType="List">','<x:ClientData ObjectType="List"><x:FmlaMacro>blocked</x:FmlaMacro>');
  reject(drawing,'<xdr:sp>','<xdr:sp macro="blocked">');
  reject(page,'<x:controlPr ','<x:controlPr macro="blocked" ');
  reject(property,'objectType="List"','objectType="List" fmlaMacro="blocked"');
});

test('A truncated bottom offset must agree with both row edges and both column origins',t=>{
  const {parts,drawing,vml}=twipFixture();
  mutate(parts,drawing,/>(15876|29199|47631)</gu,(_,v)=>'>'+({15876:15875,29199:28575,47631:47625})[v]+'<');
  const shape=b=>model(b).drawings.find(d=>d.control);
  const b=good(t,parts);
  assert.equal(shape(b).hidden,false);
  assert.throws(()=>apply(b,'setFormControlValue',{controlId:control(b).id,value:3}),/数值或范围无效/);
  apply(b,'setFormControlValue',{controlId:control(b).id,value:2});
  assert.ok(b.undo());assert.equal(control(b).value,1);assert.ok(b.redo());
  round(b,doc=>{
    const d=shape(doc);
    assert.equal(d.hidden,false);assert.equal(d.tree.hidden,true);assert.equal(d.control.value,2);
    assert.equal(d.anchorSource.to.rowOffsetEmu,54609);
    assert.equal(d.control.anchor.to.rowOffset,53975);
  },[[drawing,parts[drawing]]]);
  const reject=(...changes)=>{
    const variant={...parts};
    for(const [path,from,to] of changes)mutate(variant,path,from,to);
    const hidden=shape(good(t,variant));
    assert.equal(hidden.hidden,true,String(changes));
  };
  reject([page,'>53975<','>53976<']);
  reject([drawing,'>54609<','>54610<']);
  reject([drawing,'>47625<','>47626<']);
  reject([page,'<x:row r="6" ht="27"','<x:row r="6" ht="27.05"']);
  reject([page,'<x:row r="3" ht="27"','<x:row r="3" ht="27.05"']);
  reject([page,'<x:row r="9" ht="27"','<x:row r="9" hidden="1" ht="27"']);
  reject([page,'<x:col min="3" max="3" width="16"','<x:col min="3" max="3" width="15"']);
  reject([page,'<x:col min="4" max="4" width="16" hidden="0"','<x:col min="4" max="4" width="16" hidden="1"']);
  // Even a matching pair of boxes cannot override contradictory sheet axes.
  reject([drawing,'cy="1397000"','cy="1397635"'],[vml,'height:110pt','height:110.05pt']);
  reject([drawing,'cx="2165350"','cx="2165985"'],[vml,'width:170.5pt','width:170.55pt']);
  reject([drawing,'x="1082675"','x="1083310"'],[vml,'margin-left:85.25pt','margin-left:85.3pt']);
  reject([vml,'position:absolute;left','position:absolute;display:none;left']);
  reject([drawing,'<xdr:sp>','<xdr:sp macro="blocked">']);
});
