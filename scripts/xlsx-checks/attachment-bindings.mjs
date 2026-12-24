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
import { createXlsxDocumentSession as open, xlsxSchemaCheck } from '../xlsx-session.mjs';
import { installed } from '../document-check.mjs';
import assert from 'node:assert/strict';
import {after,test} from 'node:test';
import {createHash} from 'node:crypto';
import {join} from 'node:path';
import {readFileSync,readdirSync,writeFileSync} from 'node:fs';
import {spawnSync} from 'node:child_process';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import {linkAttachmentFixture,attachmentName} from '../check-xlsx-worksheet-attachments.mjs';

const runFiles=xlsxSchemaCheck('attachment-bindings', { iso: true });
const {inspectOoxmlRelationshipGraph}=await installed('document/dist/opc/ooxml/relationships.js');
const fx=runFiles.fixtures;
const evidence={samples:[],shared:[],schema:[]};
after(()=>{writeFileSync(runFiles.reportFile,JSON.stringify(evidence,null,2)+'\n')});
const read=name=>readFileSync(join(fx,name));
const fixture=n=>readdirSync(fx).find(name=>name.startsWith('xlsx-'+n+'-')&&(![87,101].includes(n)||name.includes('harbor'))&&/\.xls[xm]$/u.test(name));
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const original=read(linkAttachmentFixture),payload=read(attachmentName),preview=read('xlsx-97-new-cell.png');
const other=read('xlsx-97-new-floating.png');
const sheet='workbook:sheet:1',second='workbook:sheet:2';
const page='xl/worksheets/sheet1.xml',rels='xl/worksheets/_rels/sheet1.xml.rels',types='[Content_Types].xml';
const doc=(bytes,name=linkAttachmentFixture)=>open(name,bytes,{preview:false});
const zip=parts=>Buffer.from(zipSync(parts));
const grid=(s,id=sheet)=>s.ast().worksheets.get(id);
const objects=(s,id)=>grid(s,id).embeddedObjects??[];
const query=(s,scope,sheetId=sheet,extra={})=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope,sheetId,...extra}}).xlsx;
const diagnostics=(s,id=sheet)=>query(s,'diagnostics',id).items.filter(x=>x.code?.startsWith('XLSX_OLE_'));
const insertion=(sheetId=sheet,cell='B7',fileName=attachmentName,data=payload,icon=preview)=>({kind:'sheet.addFileAttachment',sheetId,
  cell,fileName,dataBase64:data.toString('base64'),previewBase64:icon.toString('base64')});
const readAttachment=(s,id,index=0)=>s.readWorkbookView({view:'worksheet-attachment',sheet:id,drawingId:grid(s,id).drawings[index].id});
const remove=(s,id=sheet,index=0)=>s.apply({kind:'sheet.deleteDrawing',sheetId:id,drawingId:grid(s,id).drawings[index].id,deleteAttachment:true});
const move=(s,id=sheet,index=0)=>s.apply({kind:'sheet.setDrawingAnchor',sheetId:id,drawingId:grid(s,id).drawings[index].id,
  anchor:{kind:'twoCell',from:{column:4,row:9,columnOffset:6,rowOffset:7},to:{column:7,row:11,columnOffset:8,rowOffset:9}}});
function checkMove(s,id=sheet) {
  const d=grid(s,id).drawings[0], position=d.attachment.anchor;
  assert.equal(d.anchor.from.column,4);
  assert.equal(d.anchor.to.row,11);
  assert.deepEqual([position.from,position.to].flatMap(p=>[p.column,p.columnOffset,p.row,p.rowOffset]),[3,57150,8,66675,6,76200,10,85725]);
}
function round(s,inspect,name=linkAttachmentFixture){
  for (const mode of ['incremental','full']){
    const {report,bytes}=s.compile({mode});
    if(mode==='incremental')assert.deepEqual(report.unplanned,[]);
    const parts=unzipSync(bytes);
    assert.deepEqual(inspectOoxmlRelationshipGraph(new Map(Object.entries(parts))).issues,[]);
    const copy=doc(bytes,name);
    try {inspect(copy,parts)} finally {copy.close()}
  }
}
function change(parts,path,from,to){
  const xml=strFromU8(parts[path]), next=xml.replace(from,to);
  assert.notEqual(xml,next,path+' '+from);
  parts[path]=strToU8(next);
}
function discard(parts,path){
  delete parts[path];
  const before=strFromU8(parts[types]);
  const after=before.replace(/<(?:\w+:)?Override\b[^>]+\/>/gu,item=>item.includes('"/'+path+'"')?'':item);
  parts[types]=strToU8(after);
}
function inserted(two,cross=false) {
  const s=doc(original);
  try{
    s.apply(insertion());
    if(two)s.apply(insertion(cross?second:sheet,'B14','二号资料.txt',Buffer.from('distinct payload'),other));
    return unzipSync(s.compile({mode:'full'}).bytes);
  } finally{s.close();}
}
function asset(book,id,index,expected,name){
  const value=readAttachment(book,id,index);
  assert.equal(value.name,name);
  assert.equal(value.byteLength,expected.length);
  assert.equal(value.sha256,sha(expected));
  assert.deepEqual(Buffer.from(value.base64,'base64'),expected);
  const d=grid(book,id).drawings[index], descriptor=query(book,'object',id,{query:d.id});
  assert.equal(descriptor.kind,'attachment');
  assert.equal(descriptor.attachment.partSha256,d.attachment.partSha256);
  assert.equal(descriptor.attachment.previewSha256,d.attachment.previewSha256);
  assert.ok(!JSON.stringify(descriptor).includes(value.base64));
}
test('C-109 native insertion, live AST reads, payload and preview digests, two independent coordinates and history',()=>{
  const s=doc(original);
  try{
    s.apply(insertion());
    asset(s,sheet,0,payload,attachmentName);
    const first=objects(s)[0];
    assert.equal(first.name,attachmentName);
    assert.equal(first.propertyRelationshipId,undefined);
    assert.equal(first.previewSha256,sha(preview));
    assert.equal(first.properties.autoPict,false);
    assert.equal(first.properties.print,true);
    assert.deepEqual(diagnostics(s),[]);
    const facts=copy=>{
      asset(copy,sheet,0,payload,attachmentName);
      const record=objects(copy)[0];
      assert.equal(record.name,first.name);
      assert.equal(record.partSha256,first.partSha256);
      assert.equal(record.previewSha256,first.previewSha256);
      assert.equal(record.relationshipId,first.relationshipId);
      const report=copy.inspectPackage({view:'workbook-package',section:'objects'}).rows.find(object=>object.kind==='ole');
      assert.deepEqual([report.name,report.fallback],[attachmentName,first.previewPartPath]);
    };
    move(s);
    checkMove(s);
    round(s,(copy,parts)=>{
      checkMove(copy);facts(copy);
      assert.equal(sha(parts[first.partPath]),first.partSha256);
      assert.equal(sha(parts[first.previewPartPath]),first.previewSha256);
    });
    s.undo();
    assert.deepEqual(objects(s)[0].anchor,first.anchor);
    s.redo();checkMove(s);
    const bytes=s.serialize();assert.throws(()=>s.apply({...insertion(),fileName:'dir/name'}));
    assert.deepEqual(s.serialize(),bytes);
    evidence.local={source:linkAttachmentFixture,fileName:attachmentName,payloadSha256:sha(payload),previewSha256:sha(preview),record:first};
  }finally{s.close();}
});
test('S-50 all nine existing /package worksheets and the opaque binary with a legacy worksheet thumbnail',()=>{
  for(const n of [59,62,67,70,73,77,81,87,94,101]){
    const name=fixture(n), bytes=read(name), unpacked=unzipSync(bytes), s=doc(bytes,name);
    try{
      const owner=[...s.ast().worksheets.values()].find(ws=>ws.embeddedObjects?.length);
      assert.ok(owner,name);
      const record=owner.embeddedObjects[0];
      assert.equal(record.kind,n===59?'oleObject':'package');
      assert.equal(record.name,n===59?'gate-results.bin':'calibration-notes.xlsx');
      assert.equal(record.partSha256,sha(unpacked[record.partPath]));
      const before=diagnostics(s,owner.id);
      if(n===59){
        assert.equal(record.previewSha256,sha(unpacked['xl/media/gate-results.png']));
        assert.deepEqual([record.anchor.from.column,record.anchor.to.row],[3,7]);
        assert.deepEqual(before.map(v=>v.code),['XLSX_OLE_DECLARATION','XLSX_OLE_PREVIEW_EXTENSION']);
      }else assert.deepEqual(before,[]);
      const verify=book=>{
        const item=query(book,'objects',owner.id,{limit:100}).items.find(o=>o.id===record.id);
        assert.equal(item.kind,'embeddedObject');
        assert.equal(item.partSha256,record.partSha256);
        assert.equal(query(book,'object',owner.id,{query:item.id}).partSha256,record.partSha256);
        assert.deepEqual(objects(book,owner.id),[record]);
        assert.deepEqual(diagnostics(book,owner.id),before);
      };
      verify(s);
      s.apply({kind:'sheet.setPrintSettings',sheetId:owner.id,printOptions:{gridLines:true}});
      round(s,(copy,parts)=>{
        verify(copy);
        assert.deepEqual(parts[record.partPath],unpacked[record.partPath]);
        if(record.previewPartPath)assert.deepEqual(parts[record.previewPartPath],unpacked[record.previewPartPath]);
      },name);
      evidence.samples.push({name,sha256:sha(bytes),owner:owner.partPath,record,diagnostics:before});
    }finally{s.close();}
  }
});

for(const cross of [false,true])for(const share of ['icon','payload','both'])test('C-109 shared '+share+(cross?' across sheets':' on same sheet')+' with independent relationships',()=>{
  const parts=inserted(true,cross);
  const secondId=cross?second:sheet;
  const owner=cross?'xl/worksheets/_rels/sheet2.xml.rels':rels;
  const drawing='xl/drawings/_rels/drawing'+(cross?2:1)+'.xml.rels';
  const sharedPayload=share!=='icon', sharedIcon=share!=='payload';
  const firstPart='xl/embeddings/oleObject1.bin',firstIcon='xl/media/image1.png';
  if(sharedPayload){
    change(parts,owner,'oleObject2.bin','oleObject1.bin');
    discard(parts,'xl/embeddings/oleObject2.bin');
  }
  if(sharedIcon){
    change(parts,drawing,'image2.png','image1.png');
    discard(parts,'xl/media/image2.png');
  }
  const source=zip(parts),s=doc(source);
  try{
    const survivor=objects(s,secondId)[cross?0:1];
    assert.equal(survivor.name,'二号资料.txt');
    assert.equal(survivor.previewSha256,sha(sharedIcon?preview:other));
    move(s);
    assert.deepEqual(objects(s,secondId)[cross?0:1],survivor);
    round(s,copy=>{checkMove(copy);assert.deepEqual(objects(copy,secondId)[cross?0:1],survivor)});
    remove(s);
    const verify=(copy,after)=>{
      assert.equal(objects(copy,secondId).length,1);
      assert.deepEqual(objects(copy,secondId)[0],survivor);
      asset(copy,secondId,0,sharedPayload?payload:Buffer.from('distinct payload'),sharedPayload?attachmentName:'二号资料.txt');
      if(after){
        assert.equal(Boolean(after[firstPart]),sharedPayload);
        assert.equal(Boolean(after[firstIcon]),sharedIcon);
        for(const path of [survivor.partPath,survivor.previewPartPath])assert.deepEqual(after[path],parts[path]);
      }
    };
    verify(s);round(s,verify);
    remove(s,secondId);
    round(s,(_,after)=>assert.deepEqual(Object.keys(after).filter(key=>/^xl\/(media|embeddings)\//u.test(key)),[]));
    s.undo();verify(s);s.undo();checkMove(s);s.undo();
    assert.deepEqual(Buffer.from(s.serialize()),source);
    evidence.shared.push({cross,share,partSha256:survivor.partSha256,previewSha256:survivor.previewSha256});
  } finally {s.close();}
});

const office='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
test('C-109 preserved legacy preview relationship, same persistence edge and missing resources stay distinct',()=>{
  for(const mode of ['old-image','payload','missing','badMarker','wrongRole','duplicate','badAspect','badUpdate','autoLoad','linked']){
    const parts=inserted(false);
    if(mode==='old-image'){
      change(parts,page,'<x:objectPr ','<x:objectPr r:id="rIcon" ');
      change(parts,rels,'</Relationships>','<Relationship Id="rIcon" Type="'+office+'/image" Target="../media/image1.png"/></Relationships>');
    }
    if(mode==='payload')change(parts,page,'<x:objectPr ','<x:objectPr r:id="rIdAttachment1" ');
    if(mode==='missing')change(parts,page,'r:id="rIdAttachment1"','r:id="missing"');
    if(mode==='badMarker')change(parts,page,'<xdr:row>6</xdr:row>','<xdr:row>1048576</xdr:row>');
    if(mode==='wrongRole')change(parts,page,'<x:objectPr ','<x:objectPr r:id="rIdDrawing1" ');
    if(mode==='duplicate')change(parts,page,/<x:oleObject [\s\S]+?<\/x:oleObject>/u,'$&$&');
    if(mode==='badAspect')change(parts,page,'DVASPECT_ICON','ICON');
    if(mode==='badUpdate')change(parts,page,'autoLoad="0"','autoLoad="0" oleUpdate="OLEUPDATE_ALWAYS"');
    if(mode==='autoLoad')change(parts,page,'autoLoad="0"','autoLoad="1"');
    if(mode==='linked')change(parts,page,'progId="Package"','progId="Package" link="unresolved" oleUpdate="OLEUPDATE_ONCALL"');
    const before=zip(parts),s=doc(before);
    try{
      assert.deepEqual(s.ast().parseDiagnostics,[]);
      const issues=diagnostics(s);
      if(mode==='old-image'||mode==='payload'){
        assert.deepEqual(issues.map(i=>i.code),mode==='payload'?[]:['XLSX_OLE_PREVIEW_EXTENSION']);
        move(s);
        round(s,(copy,parts)=>{
          checkMove(copy);
          asset(copy,sheet,0,payload,attachmentName);
          assert.ok(strFromU8(parts[page]).includes('objectPr r:id="'+(mode==='payload'?'rIdAttachment1':'rIcon')+'"'));
        });
        remove(s);
        round(s,(_,parts)=>assert.ok(!parts['xl/embeddings/oleObject1.bin']&&!parts['xl/media/image1.png']));
      }else{
        if(mode==='missing')assert.ok(issues.some(i=>i.kind==='resource'&&i.code==='XLSX_OLE_RESOURCE'));
        if(['badMarker','wrongRole','duplicate','badAspect','badUpdate'].includes(mode))assert.ok(issues.some(i=>i.kind==='package'));
        if(mode==='autoLoad'||mode==='linked')assert.deepEqual(issues,[]);
        assert.throws(()=>readAttachment(s,sheet));
        assert.throws(()=>remove(s));
        assert.throws(()=>move(s));
        assert.deepEqual(Buffer.from(s.serialize()),before);
      }
    } finally{s.close();}
  }
});
const ecma=runFiles.schema,iso=runFiles.iso;
test('S-50 object declarations on both file families, known enum values and independent flags',{skip:!ecma&&!iso},()=>{
  const defaults={locked:true,defaultSize:true,print:true,disabled:false,uiObject:false,autoFill:true,autoLine:true,autoPict:true,dde:false};
  for(const strict of [false,true]){
    const r=strict?'http://purl.oclc.org/ooxml/officeDocument/relationships':office;
    const s=strict?'http://purl.oclc.org/ooxml/spreadsheetml/main':'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
    const xdr=strict?'http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing':'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
    const xml=objects=>'<worksheet xmlns="'+s+'" xmlns:r="'+r+'" xmlns:xdr="'+xdr+'"><sheetData/><oleObjects>'+objects+'</oleObjects></worksheet>';
    const node=(n,p)=>'<xdr:'+n+'><xdr:col>'+p+'</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>'+p+'</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:'+n+'>';
    const anchor='<anchor>'+node('from',0)+node('to',2)+'</anchor>';
    const attrs=Object.entries(defaults).map(([name,value])=>name+'="'+(!value)+'"').join(' ');
    const object='<oleObject shapeId="2" progId="Package" autoLoad="0" r:id="payload" dvAspect="DVASPECT_ICON">'+
      '<objectPr '+attrs+' altText="Text" macro="Unused" r:id="payload">'+anchor+'</objectPr></oleObject>';
    const link='<oleObject shapeId="3" dvAspect="DVASPECT_CONTENT" link="external" oleUpdate="OLEUPDATE_ALWAYS"/>';
    const bad=(title,from,to)=>[title,xml(object.replace(from,to)),false];
    const cases=[
      ['minimal',xml('<oleObject shapeId="0"/>'),true],['all attributes',xml(object),true],['two objects',xml(object+link),true],
      ['on call',xml(link.replace('ALWAYS','ONCALL')),true],['defaults',xml('<oleObject shapeId="5"><objectPr>'+anchor+'</objectPr></oleObject>'),true],
      ['empty',xml(''),false],['invalid update',xml(link.replace('OLEUPDATE_ALWAYS','ONCALL')),false],
      bad('invalid aspect','DVASPECT_ICON','ICON'),bad('missing shapeId','shapeId="2"',''),
      bad('shapeId overflow','shapeId="2"','shapeId="4294967296"'),bad('negative shapeId','shapeId="2"','shapeId="-1"'),
      bad('invalid autoLoad','autoLoad="0"','autoLoad="yes"'),bad('wrong namespace','r:id="payload"','id="payload"'),
      bad('no anchor',anchor,''),bad('repeated anchor',anchor,anchor+anchor),
      bad('repeated objectPr','</objectPr>','</objectPr><objectPr>'+anchor+'</objectPr>'),
      bad('host markers',anchor,anchor.replaceAll('xdr:from','from').replaceAll('xdr:to','to')),
      ...Object.entries(defaults).map(([key,value])=>bad('invalid '+key,key+'="'+(!value)+'"',key+'="t"')),
    ];
    if(!strict)cases.push(['compiled local package',strFromU8(inserted(false)[page]),true]);
    assert.ok(ecma&&iso,'Set both schema roots');
    const source=base=>join(base,strict?'schema1':'schema4','sml.xsd');
    for(const [name,body,valid] of cases){
      const result=spawnSync('xmllint',['--nonet','--noout','--schema',source(ecma),'-'],{input:body,encoding:'utf8'});
      assert.equal(result.status,valid?0:3,name+' '+result.stderr);
    }
    const python=String.raw`
import sys,json,xmlschema
schema=xmlschema.XMLSchema10(sys.argv[1],validation='lax',allow='local',use_fallback=False)
errors=[e.message for e in schema.all_errors]
assert len(errors)==7 and sum('xml:space' in e for e in errors)==5, errors
assert all(sum('default value '+repr(v) in e for e in errors)==1 for v in ('true','false')),errors
cases,defaults=json.load(sys.stdin)
for name,value in defaults.items():assert schema.types['CT_ObjectPr'].attributes[name].default==str(value).lower()
assert schema.types['CT_OleObject'].attributes['autoLoad'].default=='false'
assert schema.types['CT_OleObject'].attributes['dvAspect'].default=='DVASPECT_CONTENT'
for key,xml,valid in cases:
    issues=list(schema.iter_errors(xml,use_defaults=False))
    assert (not issues)==valid,(key,issues)
`;
    const result=spawnSync(process.env.MOKREW_XMLSCHEMA_PYTHON??'python3',['-c',python,source(iso)],
      {input:JSON.stringify([cases,defaults]),encoding:'utf8'});
    assert.equal(result.status,0,result.stderr);
    evidence.schema.push({family:strict?'Strict':'Transitional',cases:cases.map(([name,,valid])=>({name,valid}))});
  }
});

test('C-109 shape ids from opaque payloads without a DrawingML preview stay reserved',()=>{
  const parts=inserted(false);
  change(parts,page,'</x:oleObjects>','<x:oleObject progId="Other" shapeId="2" r:id="rIdAttachment1"/></x:oleObjects>');
  const s=doc(zip(parts));
  try{
    s.apply(insertion(sheet,'B14','Another.txt',Buffer.from('Second'),other));
    assert.deepEqual(objects(s).map(o=>o.shapeId),[1,2,3]);
    assert.deepEqual(grid(s).drawings.map(d=>d.numericId),[1,3]);
    const [original,opaque]=objects(s);
    remove(s);
    remove(s);
    round(s,(copy,after)=>{
      assert.deepEqual(objects(copy),[opaque]);
      assert.deepEqual(after[original.partPath],parts[original.partPath]);
      assert.equal(grid(copy).drawings.length,0);
      assert.equal(after[original.previewPartPath],undefined);
      assert.deepEqual(diagnostics(copy),[]);
    });
  }finally{s.close();}
});

test('S-50 external links stay passive, distinct outgoing constraints for embedded content',()=>{
  const packageNs='http://schemas.openxmlformats.org/package/2006/relationships';
  for(const packagePart of [false,true]){
    const name=packagePart?fixture(62):linkAttachmentFixture;
    const source=packagePart?unzipSync(read(name)):inserted(false);
    const object=packagePart?'calibration-notes.xlsx':'oleObject1.bin';
    const target='xl/embeddings/'+object, side='xl/embeddings/_rels/'+object+'.rels';
    for(const role of ['hyperlink','image']){
      const relationship='<Relationships xmlns="'+packageNs+'"><Relationship Id="rExample" Type="'+office+'/'+role+
        '" TargetMode="External" Target="https://example.invalid/offline"/></Relationships>';
      const parts={...source,[side]:strToU8(relationship)};
      const s=doc(zip(parts),name);
      try {
        const issues=diagnostics(s);
        assert.deepEqual(issues.map(i=>i.code),role==='image'?['XLSX_OLE_RELATIONSHIP']:[]);
        if(!packagePart)assert.throws(()=>remove(s));
        s.apply({kind:'sheet.setPrintSettings',sheetId:sheet,printOptions:{gridLines:true}});
        round(s,(copy,output)=>{
          assert.deepEqual(diagnostics(copy),issues);
          assert.deepEqual(output[target],source[target]);
          assert.deepEqual(output[side],parts[side]);
        },name);
      } finally{s.close();}
    }
    const remote={...source};
    change(remote,rels,'Target="../embeddings/'+object+'"','TargetMode="External" Target="https://example.invalid/external"');
    discard(remote,target);
    const s=doc(zip(remote),name);
    try {
      const record=objects(s)[0];
      assert.equal(record.external,true);
      assert.equal(record.partSha256,undefined);
      assert.equal(record.partPath,undefined);
      assert.throws(()=>readAttachment(s,sheet));
      assert.deepEqual(diagnostics(s),[]);
      s.apply({kind:'sheet.setPrintSettings',sheetId:sheet,printOptions:{gridLines:true}});
      round(s,copy=>assert.equal(objects(copy)[0].external,true),name);
    } finally{s.close();}
  }
});
