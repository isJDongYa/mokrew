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
import { createXlsxDocumentSession, createEmptyXlsxDocumentSession, xlsxPart, xlsxSchemaCheck, xlsxFixtureBaseline } from '../xlsx-session.mjs';
import { installed } from '../document-check.mjs';
import assert from 'node:assert/strict';
import {test,after} from 'node:test';
import {resolve,join} from 'node:path';
import {mkdtempSync,readFileSync,readdirSync,writeFileSync,rmSync,mkdirSync,copyFileSync} from 'node:fs';
import {tmpdir} from 'node:os';
import {spawnSync} from 'node:child_process';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';

const runFiles=xlsxSchemaCheck('legacy-drawings', { iso: true });
const {validateXlsxPackageForSave}=await xlsxPart('spreadsheet/validation.js');
const {parseOoxmlXml,serializeOoxmlXml,childOoxmlElements}=await installed('document/dist/opc/ooxml/xmlAst.js');
const {prepareOoxmlSchemaXml}=await installed('document/dist/opc/ooxml/schemaXml.js');
const {inspectOoxmlRelationshipGraph}=await installed('document/dist/opc/ooxml/relationships.js');
const fixtures=runFiles.fixtures;
const output=runFiles.reportFile;
const ecma=runFiles.schema,iso=runFiles.iso;
const tmp=mkdtempSync(join(tmpdir(),'mokrew-legacy-'));
const evidence={parts:[],generated:[],schema:[],rejections:[]};
after(()=>{
  rmSync(tmp,{recursive:true,force:true});
  if(output)writeFileSync(output,JSON.stringify(evidence,null,2)+'\n');
});
const sheet='workbook:sheet:1',page='xl/worksheets/sheet1.xml',rels='xl/worksheets/_rels/sheet1.xml.rels';
const office='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const sml='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const xdr='http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
const vml='urn:schemas-microsoft-com:vml',excel='urn:schemas-microsoft-com:office:excel';
const supported=new Set([vml,excel,'urn:schemas-microsoft-com:office:office',office,xdr,sml]);
const opts={preview:false};
const open=(bytes,preview=false)=>createXlsxDocumentSession('legacy.xlsx',bytes,{preview});
const blank=()=>createEmptyXlsxDocumentSession('legacy.xlsx',opts);
const zip=parts=>Buffer.from(zipSync(parts));
const grid=doc=>doc.ast().worksheets.get(sheet);
const apply=(doc,kind,payload)=>doc.apply({sheetId:sheet,kind:'sheet.'+kind,...payload});
const note=(doc,cell='B2',props={})=>apply(doc,'setComment',{author:'Reviewed',cell,text:{kind:'plain',text:'Note'},...props});
const text=(parts,path)=>strFromU8(parts[path]);
const legacy=parts=>Object.keys(parts).find(p=>p.endsWith('.vml'));
const root=doc=>childOoxmlElements(doc)[0];
const mutate=(parts,path,from,to)=>{
  const source=text(parts,path), changed=source.replace(from,to);
  assert.notEqual(changed,source,path+' '+from);
  return {...parts,[path]:strToU8(changed)};
};
function reject(label,parts,reason) {
  assert.throws(()=>validateXlsxPackageForSave(new Map(Object.entries(parts))),reason);
  evidence.rejections.push(label);
}
function round(doc,inspect,preview=false) {
  for(const mode of ['incremental','full']){
    const {bytes,report}=doc.compile({mode});
    if(mode==='incremental')assert.deepEqual(report.unplanned,[]);
    const parts=unzipSync(bytes);
    assert.deepEqual(inspectOoxmlRelationshipGraph(new Map(Object.entries(parts))).issues,[]);
    const copy=open(bytes,preview);
    try { assert.deepEqual(copy.ast().parseDiagnostics,[]); inspect(copy,parts,mode); }
    finally {copy.close();}
  }
}

// Preserve the original XSD, supplying only the XML namespace dependency
// omitted by wml.xsd and shared-math.xsd. No network or schema edits in place.
function schemas(base,name) {
  const dir=join(tmp,name), source=resolve(base,'schema4');
  mkdirSync(dir);
  copyFileSync(resolve(ecma,'xml.xsd'),join(dir,'xml.xsd'));
  for(const file of readdirSync(source).filter(p=>p.endsWith('.xsd'))){
    const data=readFileSync(join(source,file),'utf8').replace(
      /(<xsd:import namespace="http:\/\/www\.w3\.org\/XML\/1998\/namespace")\s*\/>/gu,'$1 schemaLocation="xml.xsd"/>');
    writeFileSync(join(dir,file),data);
  }
  return dir;
}
const profiles=ecma&&iso?[schemas(ecma,'Ecma'),schemas(iso,'ISO2026')]:[];
function check(xsd,xml,expected=true) {
  const result=spawnSync('xmllint',['--nonet','--noout','--schema',xsd,'-'],{input:xml,encoding:'utf8'});
  if(result.error)throw result.error;
  assert.equal(result.status,expected?0:3,xsd+'\n'+result.stderr+'\n'+String(xml).slice(0,700));
  return result.stderr.trim().split('\n')[0];
}
function children(source) {
  const projected=prepareOoxmlSchemaXml(parseOoxmlXml(source),supported);
  const wrapper=root(parseOoxmlXml(projected));
  assert.equal(wrapper.name.localName,'xml');
  assert.equal(wrapper.name.namespaceUri,'');
  return childOoxmlElements(wrapper).map(child=>{
    for(const attribute of wrapper.attributes) {
      if(attribute.name.prefix!=='xmlns')continue;
      if(!child.attributes.some(a=>a.name.qualifiedName===attribute.name.qualifiedName))child.attributes.push(attribute);
    }
    return serializeOoxmlXml({kind:'document',children:[child]});
  });
}
function checkDrawing(parts,path,record) {
  const xml=text(parts,path);
  const checks=profiles.map(directory=>{
    const xsd=join(directory,'vml-main.xsd');
    // I4 §8.2 direct pass. Do not preprocess the part or introduce a wrapper declaration.
    const direct=check(xsd,parts[path],false);
    assert.match(direct,/Element 'xml': No matching global declaration/u);
    // §7.1 is a separate operation, never a fallback for direct validation.
    const elements=children(xml);
    for(const element of elements)check(xsd,element);
    return {direct,projectedChildren:elements.length};
  });
  const shapes=(xml.match(/<\w+:shape\b/gu)??[]).length;
  const notes=(xml.match(/ObjectType="Note"/gu)??[]).length;
  return {...record,path,shapes,notes,...(profiles.length?{Ecma:checks[0],ISO2026:checks[1]}:{})};
}
const baseline=xlsxFixtureBaseline(fixtures);
function originals() {
  const result=[];
  for(const name of readdirSync(fixtures).filter(n=>n.endsWith('.xlsx')).sort()){
    const bytes=readFileSync(join(fixtures,name));
    let drawings;
    try {drawings=unzipSync(bytes,{filter:entry=>entry.name.toLowerCase().endsWith('.vml')});}
    catch {continue;} // Encrypted, non-ZIP fixtures have no readable OPC entries.
    if(Object.keys(drawings).length)result.push({name,bytes,drawings});
  }
  assert.equal(result.filter(f=>baseline.has(f.name)).length,8);
  return result;
}
const files=originals();
const paper=files.find(f=>f.name.startsWith('xlsx-60-'));
const presentations=doc=>[...doc.ast().worksheets.values()].flatMap(ws=>ws.comments.map(c=>[ws.id,c.reference,c.presentation]));
function paperPicture(doc) {
  const preview=doc.preview().workbook.sheets[0].printSettings.paperImages;
  assert.deepEqual(preview.map(i=>[i.section,i.variant,i.position,i.identity,i.imagePartPath,i.width,i.height]),[
    ['footer','odd','center','42','xl/media/lab-seal.png',36,16],
    ['header','first','right','RHF','xl/media/basin-station-mark.png',36,16]
  ]);
  const page=number=>doc.readWorkbookView({view:'print',sheet:doc.ast().workbook.sheets[0].id,page:number});
  assert.equal(page(1).headerSections.right.find(run=>run.image)?.image.identity,'RHF');
  assert.equal(page(2).footerSections.center.some(run=>run.image),false);
  assert.equal(page(3).footerSections.center[0].image.identity,'42');
}
test('S-20 all VML originals, 10 note associations and first-page header image survive both compilers',()=>{
  for(const {name,bytes,drawings} of files){
    const header=name===paper.name;
    const doc=open(bytes,header);
    try{
      const before=presentations(doc);
      assert.equal(before.length,Object.values(drawings).reduce((n,data)=>n+(strFromU8(data).match(/ObjectType="Note"/gu)??[]).length,0));
      for(const [,ref,note] of before) {
        assert.equal(note.kind,'vml-note',ref);
        if (baseline.has(name)) {
          assert.equal(note.visible,false);
          assert.equal(Boolean(note.shapeId),!name.startsWith('xlsx-04-'));
        }
        assert.ok(note.anchor.from.row<=note.anchor.to.row);
      }
      if(header)paperPicture(doc);
      for(const path of Object.keys(drawings))evidence.parts.push(checkDrawing(drawings,path,{name}));
      const sheetId=before[0]?.[0]??doc.ast().workbook.sheets[0].id;
      doc.apply({kind:'sheet.setPrintSettings',sheetId,printOptions:{gridLines:true}});
      round(doc,(copy,parts)=>{
        assert.deepEqual(presentations(copy),before);
        for(const [path,data] of Object.entries(drawings))assert.deepEqual(parts[path],data,path);
        if(header)paperPicture(copy);
      },header);
    }finally{doc.close();}
  }
  const initial=evidence.parts.filter(part=>baseline.has(part.name));
  assert.equal(initial.length,9);
  assert.equal(initial.reduce((a,b)=>a+b.notes,0),10);
  assert.equal(initial.reduce((a,b)=>a+b.ISO2026.projectedChildren,0),27);
});
function noteParts() {
  const doc=blank();
  try { note(doc,'B2',{visible:true}); return unzipSync(doc.compile({mode:'full'}).bytes); }
  finally {doc.close();}
}
test('P4 §19.4.2.42/.59/.65 seven ST_TrueFalseBlank forms, omission and explicit edits',()=>{
  const parts=noteParts(), path=legacy(parts);
  for(const raw of ['','t','true','True','f','false','False',undefined]){
    const flag=name=>raw===undefined?'':'<x:'+name+'>'+raw+'</x:'+name+'>';
    const enabled=['','t','true','True'].includes(raw);
    const source=mutate(parts,path,'<x:Visible/>',['Visible','MoveWithCells','SizeWithCells'].map(flag).join(''));
    const doc=open(zip(source));
    const verify=(s,expected)=>{
      const p=grid(s).comments[0].presentation;
      assert.deepEqual([p.visible,p.moveWithCells,p.sizeWithCells],[expected,expected,expected]);
    };
    try {
      verify(doc,enabled);
      const anchor={from:{column:1,columnOffset:1025,row:1,rowOffset:300},
        to:{column:2,columnOffset:0,row:3,rowOffset:0},moveWithCells:!enabled,sizeWithCells:!enabled};
      apply(doc,'setCommentLayout',{cell:'B2',visible:!enabled,anchor});
      round(doc,(copy,after)=>{
        verify(copy,!enabled);
        const box=grid(copy).comments[0].presentation;
        assert.deepEqual(box.anchor,{from:anchor.from,to:anchor.to});
        assert.equal(text(after,path).includes('visibility:visible'),!enabled);
        assert.equal(text(after,path).includes('<x:Visible/>'),!enabled);
      });
    }finally{doc.close();}
  }
});

const kinds=['checkbox','label','group','button','radio','list','combo','scroll','spin'];
const objectTypes=['Checkbox','Label','GBox','Button','Radio','List','Drop','Scroll','Spin'];
function controlBook() {
  const doc=createEmptyXlsxDocumentSession('legacy.xlsx');
  for(const [i,controlType] of kinds.entries())apply(doc,'addFormControl',{controlType,cell:'D'+(3+i*4),name:'Local '+controlType});
  return doc;
}
test('S-20 nine control kinds, linked DrawingML ids, markers, note insertion and removal on one legacy part',()=>{
  const doc=controlBook();
  const controls=d=>d.readWorkbookView({view:'workbench'}).workbook.sheets[0].drawings.map(s=>s.control);
  try{
    const original=controls(doc);
    assert.deepEqual(original.map(control=>control.kind),kinds);
    note(doc,'B2',{visible:true});
    const mixed=unzipSync(doc.compile({mode:'full'}).bytes),path=legacy(mixed);
    evidence.generated.push(checkDrawing(mixed,path,{name:'9 controls and 1 note'}));
    if(profiles.length)check(join(profiles[0],'sml.xsd'),mixed[page]);
    round(doc,(copy,parts)=>{
      assert.deepEqual(controls(copy),original);
      assert.equal(grid(copy).comments[0].presentation.visible,true);
      const xml=text(parts,path), owner=text(parts,page);
      assert.ok(xml.includes('id="_x0000_t202"'));
      const drawing=text(parts,'xl/drawings/drawing1.xml');
      for(const [i,control] of original.entries()){
        const id=control.id, shape=xml.split('id="_x0000_s'+id+'"')[1].split('</v:shape>')[0];
        assert.ok(owner.includes('shapeId="'+id+'"'));
        assert.ok(drawing.includes('spid="_x0000_s'+id+'"'));
        assert.ok(shape.includes('ObjectType="'+objectTypes[i]+'"'));
        const start=2+i*4, span=['list','group'].includes(control.kind)?4:control.kind==='button'?2:1;
        assert.ok(shape.includes('<x:Anchor>'+[3,0,start,0,5,0,start+span,0].join(', ')+'</x:Anchor>'));
      }
    },true);
    apply(doc,'deleteComment',{cell:'B2'});
    round(doc,(copy,parts)=>{
      assert.deepEqual(controls(copy),original);
      assert.equal(grid(copy).comments.length,0);
      assert.ok(!text(parts,path).includes('ObjectType="Note"'));
    },true);
  }finally{doc.close();}
});

test('S-20 non-shape siblings survive last note deletion and orphan overrides are removed',()=>{
  const parts=noteParts(), path=legacy(parts);
  for(const extra of ['<v:rect id="retained" style="width:3pt;height:6pt"/>','<v:group id="retained"><v:oval/></v:group>','']){
    const source=extra?mutate(parts,path,'</xml>',extra+'</xml>'):
      mutate(parts,'[Content_Types].xml','</Types>','<Override PartName="/'+path+'" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/></Types>');
    const doc=open(zip(source));
    try {
      apply(doc,'deleteComment',{cell:'B2'});
      round(doc,(_,after)=>{
        if(extra)assert.ok(text(after,path).includes(extra));
        else assert.ok(!after[path]&&!text(after,'[Content_Types].xml').includes(path));
      });
    }finally{doc.close();}
  }
});

function strictParts(parts) {
  return Object.fromEntries(Object.entries(parts).map(([path,bytes])=>[path,strToU8(strFromU8(bytes)
    .replaceAll(sml,'http://purl.oclc.org/ooxml/spreadsheetml/main')
    .replaceAll(office,'http://purl.oclc.org/ooxml/officeDocument/relationships'))]));
}
test('S-20 Strict note stays text-only under both compilers, rejected layout and controls leave the workbook intact',()=>{
  const source=blank(), doc=open(zip(strictParts(unzipSync(source.serialize()))));
  source.close();
  try {
    assert.equal(doc.ast().workbook.conformance,'strict');
    note(doc);
    const before=Buffer.from(doc.serialize());
    assert.throws(()=>apply(doc,'setCommentLayout',{cell:'B2',visible:true}),/Strict/);
    assert.throws(()=>apply(doc,'addFormCheckbox',{cell:'D2',name:'Strict'}),/Transitional/);
    assert.deepEqual(Buffer.from(doc.serialize()),before);
    round(doc,(copy,parts)=>{
      assert.equal(grid(copy).comments[0].text.text,'Note');
      assert.equal(legacy(parts),undefined);
      assert.ok(!Object.values(parts).some(data=>/legacyDrawing|vmlDrawing|urn:schemas-microsoft-com:vml/u.test(strFromU8(data))));
    });
  }finally{doc.close();}
  reject('Strict VML',strictParts(noteParts()),/legacyDrawing|VML/);
});

test('S-20 direct relationships, wrapper, image targets, client identity, flags and anchor inversions',()=>{
  const parts=noteParts(), path=legacy(parts);
  for(const [label,file,from,to,reason] of [
    ['missing id',page,' r:id="rIdVmlComments1"','',/legacyDrawing/],
    ['wrong namespace',page,'r:id="rIdVmlComments1"','id="rIdVmlComments1"',/legacyDrawing/],
    ['wrong role',rels,'/vmlDrawing"','/image"',/legacyDrawing/],
    ['orphan link',page,'<legacyDrawing r:id="rIdVmlComments1"/>','',/Unbound XLSX VML/],
    ['external VML',rels,'Target="../drawings/vmlDrawing1.vml"','Target="https://example.invalid/part.vml" TargetMode="External"',/legacyDrawing/],
    ['wrong MIME','[Content_Types].xml','officedocument.vmlDrawing','officedocument.invalid',/VML content type/],
    ['wrong wrapper namespace',path,'<xml ','<xml xmlns="urn:other" ',/VML drawing root/],
    ['wrong cell',path,'<x:Row>1','<x:Row>3',/VML Note|corresponding/],
    ['duplicate flag',path,'<x:Visible/>','<x:Visible/><x:Visible/>',/VML Visible/],
    ['illegal flag',path,'<x:Visible/>','<x:SizeWithCells>yes</x:SizeWithCells>',/VML SizeWithCells/],
    ['reversed horizontal',path,'5, 31, 5, 1','2, 13, 5, 1',/Anchor end/],
    ['reversed vertical',path,'5, 31, 5, 1','5, 31, 1, 1',/Anchor end/],
    ['outside grid',path,'5, 31, 5, 1','16384, 31, 5, 1',/Anchor coordinate/],
    ['missing offset',path,'5, 31, 5, 1','5, 31, 5',/Anchor is invalid/],
    ['duplicate shape',path,'</xml>','<v:shape id="_x0000_s1025"/></xml>',/Duplicate XLSX VML/],
  ])reject(label,mutate(parts,file,from,to),reason);
  reject('orphan VML part',{...parts,'xl/drawings/unused.vml':parts[path]},/Unbound XLSX VML part/);
  const hf=unzipSync(paper.bytes),h=legacy(hf),r='xl/drawings/_rels/paperPictures.vml.rels';
  reject('unknown image id',mutate(hf,h,'rBasinMark','unknownImage'),/VML image reference/);
  reject('non-image relation',mutate(hf,r,'/image"','/chart"'),/VML image relationship/);
  reject('non-image target',mutate(hf,r,'../media/basin-station-mark.png','../workbook.xml'),/VML image relationship/);
  reject('missing header link',mutate(hf,page,/(legacyDrawingHF \w+:id=")[^"]+"/u,'$1missing"'),/legacyDrawingHF/);
});

test('S-20 P4 §7.1 selected children, extension removal and separate DrawingML compatibility namespace',()=>{
  const parts=noteParts(), part=legacy(parts);
  const compat='http://schemas.openxmlformats.org/drawingml/2006/compatibility';
  const mc='http://schemas.openxmlformats.org/markup-compatibility/2006';
  const selected=mutate(parts,part,'<xml ','<xml xmlns:mc="'+mc+'" xmlns:extra="urn:mokrew:sample" mc:Ignorable="extra" ');
  const sample=mutate(selected,part,'</xml>','<extra:future/><mc:AlternateContent><mc:Choice Requires="extra"><extra:unknown/></mc:Choice>'+
    '<mc:Fallback><v:rect id="fallback"/></mc:Fallback></mc:AlternateContent></xml>');
  const doc=open(zip(sample));
  try{
    assert.equal(grid(doc).comments[0].presentation.visible,true);
    doc.apply({kind:'sheet.setCell',sheet,cell:'A1',value:19});
    round(doc,(_,output)=>assert.deepEqual(output[part],sample[part]));
  }finally{doc.close();}
  const shape=text(selected,part).match(/<v:shape\b[\s\S]*?<\/v:shape>/u)[0];
  const branches=mutate(selected,part,shape,'<mc:AlternateContent><mc:Choice Requires="extra">'+shape+
    '</mc:Choice><mc:Fallback>'+shape+'</mc:Fallback></mc:AlternateContent>');
  const branched=open(zip(branches));
  try {
    apply(branched,'setCommentLayout',{cell:'B2',visible:false});
    round(branched,(copy,after)=>{
      assert.equal(grid(copy).comments[0].presentation.visible,false);
      assert.ok(text(after,part).includes(shape+'</mc:Choice>'));
      assert.equal((text(after,part).match(/<x:Visible\/>/gu)??[]).length,1);
    });
  }finally{branched.close();}
  const projected=children(text(sample,part));
  assert.equal(projected.length,4);
  assert.ok(projected[3].includes('id="fallback"'));
  for(const directory of profiles)for(const child of projected)check(join(directory,'vml-main.xsd'),child);
  for(const attributes of ['',' spid="_x0000_s1025"']){
    const markup='<c:legacyDrawing xmlns:c="'+compat+'"'+attributes+'/>';
    if(profiles.length)check(join(profiles[1],'dml-compatibility.xsd'),markup);
    const ext='<extLst><ext uri="urn:sample">'+markup+'</ext></extLst>';
    const changed=mutate(parts,page,'</worksheet>',ext+'</worksheet>');
    validateXlsxPackageForSave(new Map(Object.entries(changed)));
  }
  if(profiles.length)check(join(profiles[1],'dml-compatibility.xsd'),'<legacyDrawing xmlns="'+sml+'"/>',false);
});

const marker=(name,column,row)=>'<xdr:'+name+'><xdr:col>'+column+'</xdr:col><xdr:colOff>1pt</xdr:colOff>'+
  '<xdr:row>'+row+'</xdr:row><xdr:rowOff>-1</xdr:rowOff></xdr:'+name+'>';
function controlCases(strict){
  const ns=strict?'http://purl.oclc.org/ooxml/spreadsheetml/main':sml;
  const rel=strict?'http://purl.oclc.org/ooxml/officeDocument/relationships':office;
  const drawing=strict?'http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing':xdr;
  const host=rows=>'<worksheet xmlns="'+ns+'" xmlns:xdr="'+drawing+'" xmlns:r="'+rel+'"><sheetData/><controls>'+rows+'</controls></worksheet>';
  const flags=['locked','defaultSize','print','disabled','recalcAlways','uiObject','autoFill','autoLine','autoPict'];
  const props=flags.map((flag,i)=>flag+'="'+['true','false','1','0'][i%4]+'"').join(' ')+
    ' macro="Unused" altText="Local" linkedCell="A1" listFillRange="B1:B2" cf="pict" r:id="properties"';
  const control='<control shapeId="1025" name="One" r:id="ctrl"><controlPr '+props+'>'+
    '<anchor moveWithCells="true" sizeWithCells="0">'+marker('from',0,0)+marker('to',2,3)+'</anchor></controlPr></control>';
  const first=host(control);
  const bad=(label,from,to)=>[label,first.replace(from,to),false,false];
  return [
    ['all attributes',first,true,true],['minimal',host('<control shapeId="0" r:id="ctrl"/>'),true,true],
    ['defaults',host(control.replace(props,'').replace(' moveWithCells="true" sizeWithCells="0"','')),true,true],
    ['multiple',host(control+control.replace('1025','1026').replace('One','Two')),true,true],
    ['z-order',first.replace('<anchor ','<anchor z-order="4294967295" '),false,true],
    bad('empty controls',control,''),bad('missing id',' r:id="ctrl"',''),bad('wrong id namespace','r:id="ctrl"','id="ctrl"'),
    bad('missing shapeId',' shapeId="1025"',''),bad('negative shapeId','1025','-1'),bad('overflow shapeId','1025','4294967296'),
    bad('missing anchor',/<anchor[\s\S]*<\/anchor>/u,''),bad('second controlPr','</controlPr>','</controlPr><controlPr/>'),
    bad('missing marker',marker('from',0,0),''),bad('two from',marker('to',2,3),marker('from',2,3)),
    bad('reversed markers',marker('from',0,0)+marker('to',2,3),marker('to',2,3)+marker('from',0,0)),
    bad('wrong marker namespace',drawing,'urn:other'),bad('missing rowOff','<xdr:rowOff>-1</xdr:rowOff>',''),
    bad('unknown measure','1pt','1pixel'),bad('negative cell','<xdr:col>0','<xdr:col>-1'),
    bad('bad move','moveWithCells="true"','moveWithCells="yes"'),bad('bad size','sizeWithCells="0"','sizeWithCells="f"'),
    bad('negative z-order','<anchor ','<anchor z-order="-1" '),bad('overflow z-order','<anchor ','<anchor z-order="4294967296" '),
    ...flags.map(flag=>bad('invalid '+flag,new RegExp(flag+'="[^"]+"','u'),flag+'="wrong"')),
  ];
}
for(const strict of [false,true]){
  const family=strict?'Strict':'Transitional',schema=strict?'schema1':'schema4';
  if(profiles.length)test('CT_Controls, CT_Control, CT_ControlPr, CT_ObjectAnchor '+family+' XSD',()=>{
    const cases=controlCases(strict);
    for(const [,xml,valid] of cases)check(resolve(ecma,schema,'sml.xsd'),xml,valid);
    // Check the unmodified 2026 declarations despite seven unrelated attachment diagnostics.
    const code=String.raw`
import json,sys,xmlschema
model=xmlschema.XMLSchema10(sys.argv[1],validation='lax',allow='local',use_fallback=False)
errors=[e.message for e in model.all_errors]
assert len(errors)==7 and sum('xml:space' in e for e in errors)==5,errors
assert all(sum('default value '+repr(v) in e for e in errors)==1 for v in ('true','false')),errors
defaults={'locked':'true','defaultSize':'true','print':'true','disabled':'false','recalcAlways':'false','uiObject':'false','autoFill':'true','autoLine':'true','autoPict':'true','cf':'pict'}
for field,default in defaults.items():assert model.types['CT_ControlPr'].attributes[field].default==default
for field,default in [('moveWithCells','false'),('sizeWithCells','false'),('z-order','0')]:
    assert model.types['CT_ObjectAnchor'].attributes[field].default==default
for label,xml,_,valid in json.load(sys.stdin):
    issues=list(model.iter_errors(xml,use_defaults=False))
    assert (not issues)==valid,(label,issues)
`;
    const result=spawnSync(process.env.MOKREW_XMLSCHEMA_PYTHON??'python3',['-c',code,resolve(iso,schema,'sml.xsd')],
      {input:JSON.stringify(cases),encoding:'utf8'});
    assert.equal(result.status,0,result.stderr);
    evidence.schema.push({family,cases:cases.map(([label,,Ecma,ISO2026])=>({label,Ecma,ISO2026}))});
  });
}

test('CT_Control relationships and shape identity, explicit layer order and coincident anchors',()=>{
  const doc=controlBook();
  const original=unzipSync(doc.compile({mode:'full'}).bytes);
  doc.close();
  for(const [label,from,to,reason] of [
    ['missing control relationship',' r:id="rIdFormControl"','',/control relationship/],
    ['wrong control relationship','r:id="rIdFormControl"','r:id="rIdDrawing1"',/control relationship/],
    ['invalid property bag','<controlPr ','<controlPr r:id="rIdDrawing1" ',/control relationship/],
    ['duplicate control shape','shapeId="1026"','shapeId="1025"',/control shapeId/],
    ['invalid control flag','defaultSize="0"','defaultSize="truee"',/defaultSize/],
    ['invalid control layer','<anchor ','<anchor z-order="-1" ',/z-order/],
    ['wrong marker order','xdr:from','xdr:to',/anchor/],
    ['invalid marker offset','<xdr:colOff>0','<xdr:colOff>5px',/anchor/],
  ]){
    const damaged=label==='wrong marker order'?mutate(original,page,/<xdr:from>(.+?)<\/xdr:from>/u,'<xdr:to>$1</xdr:to>'):mutate(original,page,from,to);
    reject(label,damaged,reason);
  }
  const markers=text(original,page).match(/<anchor\b.*?<\/anchor>/gu);
  const two=mutate(original,page,markers[1],markers[0].replace('moveWithCells="1"','sizeWithCells="1" z-order="9"'));
  const layered=open(zip(two),true);
  try{
    const positions=book=>{
      const controls=book.readWorkbookView({view:'workbench'}).workbook.sheets[0].drawings.map(d=>d.control);
      assert.equal(controls.at(-1).id,'1026');
      assert.ok(controls.slice(0,-1).every(c=>c.anchor.zOrder===0));
      return controls.toSorted((a,b)=>Number(a.id)-Number(b.id)).map(c=>c.anchor);
    };
    const initial=positions(layered);
    assert.deepEqual(initial[0].from,initial[1].from);
    assert.deepEqual(initial[0].to,initial[1].to);
    assert.deepEqual(initial.slice(0,2).map(p=>[p.zOrder,p.moveWithCells,p.sizeWithCells]),[[0,true,false],[9,false,true]]);
    apply(layered,'setFormCheckboxState',{controlId:'1025',checked:true});
    round(layered,(copy,parts)=>{
      assert.deepEqual(positions(copy),initial);
      assert.equal(text(parts,page).match(/z-order="9"/gu)?.length,1);
    },true);
  }finally{layered.close();}
});

test('S-20 move a control using two-cell, one-cell and absolute coordinates without shifting another control',()=>{
  const source=controlBook();
  const original=unzipSync(source.compile({mode:'full'}).bytes);
  source.close();
  const doc=open(zip(mutate(original,page,'<anchor ','<anchor z-order="8" ')),true);
  const drawings=book=>book.readWorkbookView({view:'workbench'}).workbook.sheets[0].drawings;
  try {
    const initial=drawings(doc), drawingId=initial.find(d=>d.control.id==='1025').id;
    assert.equal(initial.at(-1).id,drawingId);
    const siblings=items=>items.filter(d=>d.id!==drawingId).map(d=>d.control);
    const from={row:5,column:4,columnOffset:4,rowOffset:3};
    const to={row:9,column:6,columnOffset:8,rowOffset:9};
    const positions=[
      [{kind:'twoCell',from,to},[3,4,4,3,5,8,8,9]],
      [{kind:'oneCell',from:{row:1,column:1,columnOffset:2,rowOffset:4},width:12,height:9},[0,2,0,4,0,14,0,13]],
      [{kind:'absolute',x:5,y:1,width:12,height:14},[0,5,0,1,0,17,0,15]],
    ];
    for(const [anchor,expected] of positions) {
      apply(doc,'setDrawingAnchor',{drawingId,anchor});
      round(doc,(copy,parts)=>{
        const next=drawings(copy), moved=next.find(d=>d.id===drawingId), control=moved.control;
        assert.equal(next.at(-1).id,drawingId);
        assert.equal(moved.anchor.kind,anchor.kind);
        assert.deepEqual(siblings(next),siblings(initial));
        assert.equal(control.anchor.zOrder,8);
        assert.equal(control.anchor.moveWithCells,true);
        const points=[control.anchor.from,control.anchor.to].flatMap(p=>[p.column,p.columnOffset/9525,p.row,p.rowOffset/9525]);
        assert.deepEqual(points,expected);
        const xml=text(parts,legacy(parts));
        assert.ok(xml.includes('<x:Anchor>'+expected.join(', ')+'</x:Anchor>'));
      },true);
    }
  }finally{doc.close();}
});
