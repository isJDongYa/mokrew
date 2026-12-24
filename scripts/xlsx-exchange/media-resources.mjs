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
import { createXlsxDocumentSession as open, createEmptyXlsxDocumentSession as blank, xlsxPart, xlsxFixtureBaseline, xlsxReference } from '../xlsx-session.mjs';
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {crc32} from 'node:zlib';
import {test,after} from 'node:test';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';

const {validateXlsxPackageForSave}=await xlsxPart('spreadsheet/validation.js');
const {fixtures,output}=documentCheck('xlsx','media-resources');
const read=file=>readFileSync(join(fixtures,file));
const evidence={packages:{},nonZip:[],roles:{},cases:[],samples:[]};
const modes=['incremental','full'];
const rel='http://schemas.openxmlformats.org/package/2006/relationships';
const strict='http://purl.oclc.org/ooxml/officeDocument/relationships';
const tr='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const opc=rel+'/metadata/thumbnail',p1=strict+'/metadata/thumbnail';
const packageRels='_rels/.rels',types='[Content_Types].xml',workbookRels='xl/_rels/workbook.xml.rels';
const sheetId='workbook:sheet:1',sheet='xl/worksheets/sheet1.xml',sheetRels='xl/worksheets/_rels/sheet1.xml.rels';
const thumb='metadata/mini.payload',image='xl/media/station-reference-floating.png';
const drawing='xl/drawings/survey-images.xml',drawingRels='xl/drawings/_rels/survey-images.xml.rels';
const pictureFile='xlsx-97-native-worksheet-images.xlsx';
const offline='https://image.example.invalid/attachment';
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const png=read('xlsx-97-new-cell.png');
const validate=z=>validateXlsxPackageForSave(new Map(Object.entries(z)));
const rows=(b,scope,extra)=>b.readWorkbookView({view:'xlsx-agent-ast',selector:{scope,limit:100,...extra}}).xlsx.items;
const resources=b=>rows(b,'extensions').filter(v=>v.kind==='media');
const thumbnail=(b,source)=>b.inspectPackage({view:'workbook-package',section:'thumbnail',source});
const edit=(b,kind,fields)=>b.apply({kind:'sheet.'+kind,sheetId,...fields});
const touch=b=>edit(b,'setTypedCell',{cell:'AA2',content:{kind:'number',value:17}});
function replace(z,path,from,to){
  const old=strFromU8(z[path]),next=old.replace(from,to);
  assert.notEqual(next,old,path);
  z[path]=strToU8(next);
}
function addRel(z,path,id,type,target,external=false){
  if(!z[path])z[path]=strToU8('<Relationships xmlns="'+rel+'"></Relationships>');
  replace(z,path,'</Relationships>','<Relationship Id="'+id+'" Type="'+type+'" Target="'+target+'"'+
    (external?' TargetMode="External"':'')+'/></Relationships>');
}
function addResource(z,path,mime,bytes){
  z[path]=Uint8Array.from(bytes);
  replace(z,types,'</Types>','<Override PartName="/'+path+'" ContentType="'+mime+'"/></Types>');
}
function build(family='transitional',type=opc){
  const b=blank('example.xlsx');
  try{
    if(family==='strict')b.apply({kind:'document.setConformance',conformance:family});
    const z=unzipSync(b.serialize());
    addResource(z,thumb,'image/png',png);
    addRel(z,packageRels,'mini',type,thumb);
    return z;
  }finally{b.close()}
}
function recheck(b,inspect,filename='saved.xlsx'){
  const hashes={};
  for(const mode of modes){
    const {bytes,report}=b.compile({mode});
    if(mode==='incremental')assert.deepEqual(report.unplanned,[]);
    const copy=open(filename,bytes);
    try{
      inspect(copy,unzipSync(bytes),mode);
      hashes[mode]=sha(bytes);
    }finally{copy.close()}
  }
  return hashes;
}
let cases=0;
function check(name,fn){
  cases++;
  test('S-51 '+name,()=>{
    fn();
    evidence.cases.push(name);
  });
}
for(const [family,type] of [['strict',p1],['strict',opc],['transitional',opc]]){
  check(family+' '+(type===p1?'P1':'OPC')+' thumbnails use source-scoped ids, one shared payload',()=>{
    const z=build(family,type);
    addRel(z,sheetRels,'mini',type,'../../'+thumb);
    validate(z);
    const b=open('owner.xlsx',zipSync(z),{deferredResources:true,preview:false});
    try{
      const items=resources(b);
      assert.equal(items.length,2);
      assert.deepEqual(items.map(v=>v.sourcePart).sort(),['',sheet]);
      assert.ok(items.every(v=>v.uses===2&&v.policy==='internal'&&v.readOnly&&v.partPath===thumb));
      assert.throws(()=>thumbnail(b,thumb));
      for(const owner of ['',sheet])assert.deepEqual(thumbnail(b,owner),
        {section:'thumbnail',mediaType:'image/png',base64:png.toString('base64')});
      assert.equal(b.resourceStatus(thumb).state,'loaded');
      assert.deepEqual(b.inspectPackage({view:'workbook-package'}).thumbnails,[thumb]);
      touch(b);
      recheck(b,(copy,parts)=>{
        assert.deepEqual(resources(copy),items);
        assert.deepEqual(parts[thumb],z[thumb]);
        assert.equal(thumbnail(copy,sheet).base64,png.toString('base64'));
        assert.throws(()=>copy.readPreviewResource(thumb));
      });
    }finally{b.close()}
  });
}
check('a large package preview stays compressed until requested',()=>{
  const path='metadata/mini.png',z=build();
  const chunk=Buffer.alloc(140000,65);
  chunk.writeUInt32BE(chunk.length-12,0);
  chunk.write('tEXtNote\0',4,'latin1');
  chunk.writeUInt32BE(crc32(chunk.subarray(4,-4)),chunk.length-4);
  const bytes=Buffer.concat([png.subarray(0,33),chunk,png.subarray(33)]);
  for(const file of [types,packageRels])replace(z,file,thumb,path);
  delete z[thumb];
  z[path]=bytes;
  const b=open('large.xlsx',zipSync(z,{level:0}),{deferredResources:true,preview:false});
  try{
    assert.equal(b.resourceStatus(path).state,'unloaded');
    assert.equal(resources(b)[0].partPath,path);
    assert.throws(()=>thumbnail(b,path));
    touch(b);
    assert.equal(b.resourceStatus(path).state,'unloaded');
    assert.equal(thumbnail(b).base64,bytes.toString('base64'));
    assert.equal(b.resourceStatus(path).state,'loaded');
  }finally{b.close()}
});
check('P1 thumbnail is mapped to a package thumbnail during strict migration',()=>{
  const b=open('convert.xlsx',zipSync(build('strict',p1)));
  try{
    b.apply({kind:'document.setConformance',conformance:'transitional'});
    recheck(b,(copy,z)=>{
      assert.equal(copy.ast().workbook.conformance,'transitional');
      assert.ok(strFromU8(z[packageRels]).includes('"'+opc+'"'));
      assert.equal(thumbnail(copy).base64,png.toString('base64'));
    });
  }finally{b.close()}
});

for(const [reason,mutate] of [
  ['duplicate-thumbnail',z=>addRel(z,packageRels,'mini2',opc,thumb)],
  ['external-thumbnail',z=>replace(z,packageRels,'Target="'+thumb+'"','TargetMode="External" Target="'+offline+'"')],
  ['thumbnail-conformance',z=>replace(z,packageRels,opc,p1)],
  ['non-image-content-type',z=>replace(z,types,'image/png','application/octet-stream')],
  ['unexpected-media-relationship',z=>addRel(z,'metadata/_rels/mini.payload.rels','other',tr+'/image',offline,true)],
  ['missing-part',z=>{delete z[thumb]}],
]){
  check('reject '+reason,()=>{
    const z=build();
    mutate(z);
    assert.throws(()=>validate(z),reason==='missing-part'?/missing|not found/iu:new RegExp(reason));
  });
}
check('an invented Transitional thumbnail type is not OPC metadata',()=>{
  const z=build('transitional',tr+'/metadata/thumbnail');
  assert.throws(()=>validate(z),/thumbnail-conformance/u);
});
check('corrupt thumbnail does not break cell edits, valid photos or other owners',()=>{
  const z=unzipSync(read(pictureFile));
  addResource(z,thumb,'image/png',png);
  addRel(z,packageRels,'bad',opc,thumb);
  addRel(z,sheetRels,'good',opc,'../media/station-reference-floating.png');
  z[thumb][32]^=1;
  const b=open(pictureFile,zipSync(z));
  try{
    const verify=(copy,parts)=>{
      assert.throws(()=>thumbnail(copy),/不一致/u);
      assert.equal(thumbnail(copy,sheet).base64,Buffer.from(z[image]).toString('base64'));
      assert.deepEqual(parts[thumb],z[thumb]);
      assert.deepEqual(Buffer.from(copy.readPreviewResource(image).bytes),Buffer.from(z[image]));
    };
    touch(b);
    recheck(b,verify);
  }finally{b.close()}
});

for(const [label,expected,mutate] of [
  ['png-crc','invalid-image-data',z=>{z[image][32]^=1}],
  ['png-signature-only','invalid-image-data',z=>{z[image]=z[image].slice(0,8)}],
  ['declared-mime','invalid-image-data',z=>replace(z,types,'/'+image+'" ContentType="image/png"','/'+image+'" ContentType="image/jpeg"')],
  ['link-to-internal','invalid-relationship',z=>replace(z,drawing,/r:embed="rShared"/gu,'r:link="rShared"')],
  ['embed-to-external','invalid-relationship',z=>replace(z,drawingRels,'Target="../media/station-reference-floating.png"','TargetMode="External" Target="'+offline+'"')],
  ['link-to-external',undefined,z=>{
    replace(z,drawing,/r:embed="rShared"/gu,'r:link="rShared"');
    replace(z,drawingRels,'Target="../media/station-reference-floating.png"','TargetMode="External" Target="'+offline+'"');
  }],
]){
  check(label+' has no raster preview or extraction through the editor',()=>{
    const z=unzipSync(read(pictureFile));
    mutate(z);
    const b=open(pictureFile,zipSync(z));
    try{
      const inspect=copy=>{
        const first=rows(copy,'objects',{sheetId})[0];
        assert.equal(first.resourceDiagnostic?.code,expected);
        assert.throws(()=>copy.readWorkbookView({view:'sheet-picture-source',sheetId,drawingId:first.id}));
        assert.throws(()=>copy.readPreviewResource(image));
        if(label.endsWith('external'))assert.equal(resources(copy).find(r=>r.relationshipId==='rShared').policy,'never-fetch');
      };
      inspect(b);
      touch(b);
      recheck(b,inspect);
    }finally{b.close()}
  });
}
check('crop and replace one use of a photo shared with a thumbnail and a second shape',()=>{
  const z=unzipSync(read(pictureFile));
  addRel(z,packageRels,'sharedThumb',opc,image);
  const b=open(pictureFile,zipSync(z));
  try{
    const [first,second]=rows(b,'objects',{sheetId});
    const corrupt=Buffer.from(png);
    corrupt[32]^=1;
    const before=b.state(),drawingId=first.id;
    assert.throws(()=>edit(b,'replaceDrawingImage',{drawingId,mimeType:'image/png',dataBase64:corrupt.toString('base64')}));
    assert.deepEqual(b.state(),before);
    edit(b,'setDrawingCrop',{drawingId,crop:{left:.2,top:.1,right:0,bottom:.1}});
    edit(b,'replaceDrawingImage',{drawingId,mimeType:'image/png',dataBase64:png.toString('base64')});
    const current=resources(b);
    assert.ok(current.some(item=>item.partPath===image&&item.uses===2&&item.role==='thumbnail'));
    const changed=rows(b,'objects',{sheetId})[0].resourcePartPath;
    assert.ok(current.some(item=>item.role==='image'&&item.partPath===changed));
    recheck(b,(copy,parts)=>{
      assert.deepEqual(resources(copy),current);
      const [a,c]=rows(copy,'objects',{sheetId});
      assert.deepEqual(c,second);
      assert.equal(a.crop.left,.2);
      assert.equal(a.crop.top,.1);
      assert.notEqual(a.resourcePartPath,image);
      assert.deepEqual(Buffer.from(parts[a.resourcePartPath]),png);
      assert.deepEqual(parts[image],z[image]);
      assert.equal(thumbnail(copy).base64,Buffer.from(z[image]).toString('base64'));
    });
  }finally{b.close()}
});
for(const [family,base] of [['strict',strict],['transitional',tr]])check(family+' non-spreadsheet attachments are inert',()=>{
  const z=build(family);
  const mime=['application/x-font-ttf','application/x-fontdata','application/vnd.openxmlformats-officedocument.obfuscatedFont',
    'audio/wav','video/mp4','application/octet-stream'];
  const roles=['font','font','font','audio','video','media'];
  for(const [i,type] of mime.entries()){
    const path='extras/data'+i+'.bin';
    addResource(z,path,type,strToU8('inert-payload-'+i));
    addRel(z,workbookRels,'ref'+i,(i===5?'http://schemas.microsoft.com/office/2007/relationships':base)+'/'+roles[i],'../'+path);
  }
  addRel(z,workbookRels,'outside',base+'/audio',offline,true);
  addRel(z,packageRels,'wrong',base+'/image',thumb);
  const b=open('mixed.xlsx',zipSync(z));
  try{
    const inspect=(copy,parts)=>{
      const items=resources(copy);
      const issues=rows(copy,'diagnostics').filter(i=>i.code==='XLSX_MEDIA_RELATIONSHIP');
      assert.equal(issues.length,8);
      for(const row of items.filter(v=>v.role!=='thumbnail')){
        assert.equal(row.issue,'unsupported-'+row.role+'-owner');
        assert.equal(row.policy,row.external?'never-fetch':'preserve-payload');
        if(!row.external)assert.deepEqual(parts[row.partPath],z[row.partPath]);
        if(row.role==='font')assert.equal(copy.ast().source.parts.find(p=>p.path===row.partPath).representation,'deferred-resource');
      }
      assert.equal(thumbnail(copy).base64,png.toString('base64'));
      assert.ok(!JSON.stringify(items).includes(offline));
    };
    inspect(b,z);
    touch(b);
    recheck(b,inspect);
  }finally{b.close()}
});

check('a false image suffix in a rich-value relationship cannot expose a payload',()=>{
  const z=unzipSync(read(pictureFile));
  replace(z,'xl/richData/_rels/station-images.xml.rels',tr+'/image','urn:example:unknown/image');
  const b=open(pictureFile,zipSync(z));
  try{
    assert.throws(()=>b.readPreviewResource('xl/media/station-reference-cell.png'));
    assert.deepEqual(Buffer.from(b.readPreviewResource(image).bytes),Buffer.from(z[image]));
  }finally{b.close()}
});
for(const kind of ['vml','drawingHF','rich-value','ole'])check('corrupt '+kind+' raster is isolated',()=>{
  const paper=['vml','drawingHF'].includes(kind);
  const filename=paper?'xlsx-60-north-basin-print-images.xlsx':kind==='ole'?'xlsx-59-harbor-archive-objects.xlsm':pictureFile;
  const targets={vml:'basin-station-mark.png',drawingHF:'lab-seal.png','rich-value':'station-reference-cell.png',ole:'gate-results.png'};
  const path='xl/media/'+targets[kind];
  const z=unzipSync(read(filename));
  z[path][32]^=1;
  const b=open(filename,zipSync(z));
  try{
    const inspect=(copy,parts)=>{
      assert.deepEqual(parts[path],z[path]);
      if(kind==='ole'){
        const objectImage=part=>copy.inspectPackage({view:'workbook-package',section:'object-image',part});
        assert.throws(()=>objectImage(path));
        assert.equal(objectImage('xl/media/ink-fallback.png').mediaType,'image/png');
      }else{
        assert.throws(()=>copy.readPreviewResource(path));
        if(paper){
          const remaining=copy.preview().workbook.sheets[0].printSettings.paperImages;
          assert.deepEqual(remaining.map(p=>p.imagePartPath),['xl/media/'+targets[kind==='vml'?'drawingHF':'vml']]);
        }else{
          assert.throws(()=>copy.readWorkbookView({view:'sheet-picture-source',sheetId,drawingId:sheetId+':cell:B2'}));
          assert.deepEqual(Buffer.from(copy.readPreviewResource(image).bytes),Buffer.from(z[image]));
        }
      }
    };
    inspect(b,z);
    touch(b);
    recheck(b,inspect,filename);
  }finally{b.close()}
});
check('GIF thumbnails and structurally invalid raster headers',()=>{
  const gif=Buffer.from('R0lGODlhAQABAIAAAAAAAP///ywAAAAAAQABAAACAUwAOw==','base64');
  for(const [mime,data,valid] of [
    ['image/gif',gif,true],
    ['image/gif',Buffer.concat([gif.subarray(0,19),Buffer.from([0x3b])]),false],
    ['image/jpeg',Buffer.from('ffd8ffe000220033445566ffd9','hex'),false],
    ['image/webp',Buffer.from('524946460c000000574542505650382000000000','hex'),false],
  ]){
    const z=build();
    replace(z,types,'image/png',mime);
    z[thumb]=data;
    const b=open('headers.xlsx',zipSync(z));
    try{
      if(valid)assert.equal(thumbnail(b).base64,data.toString('base64'));
      else assert.throws(()=>thumbnail(b),/不一致/u);
    }finally{b.close()}
  }
});
check('JPEG thumbnail lookup, crop and replacement',()=>{
  const jpeg=readFileSync(xlsxReference('media','fill.jpg'));
  evidence.jpeg=sha(jpeg);
  const z=unzipSync(read(pictureFile));
  addResource(z,thumb,'image/jpeg',jpeg);
  addRel(z,packageRels,'mini',opc,thumb);
  const b=open(pictureFile,zipSync(z));
  try{
    const drawingId=rows(b,'objects',{sheetId})[0].id;
    edit(b,'replaceDrawingImage',{drawingId,mimeType:'image/jpeg',dataBase64:jpeg.toString('base64')});
    edit(b,'setDrawingCrop',{drawingId,crop:{top:0,left:.25,right:.25,bottom:0}});
    recheck(b,copy=>{
      assert.equal(thumbnail(copy).base64,jpeg.toString('base64'));
      const row=rows(copy,'objects',{sheetId})[0];
      assert.equal(row.crop.left,.25);
      assert.deepEqual(Buffer.from(copy.readPreviewResource(row.resourcePartPath).bytes),jpeg);
    });
  }finally{b.close()}
});

check('local media relationships and SHA-256 survive an AST edit and both compile modes',()=>{
  for(const filename of [...xlsxFixtureBaseline(fixtures)].filter(f=>/\.(?:xlsx|xlsm|xltx|xltm)$/iu.test(f)).sort()){
    const input=read(filename);
    if(input.readUInt32LE(0)!==0x04034b50){evidence.nonZip.push(filename);continue}
    const ext=filename.split('.').at(-1);
    evidence.packages[ext]=(evidence.packages[ext]??0)+1;
    const rels=unzipSync(input,{filter:e=>e.name.endsWith('.rels')});
    const count=Object.values(rels).reduce((n,data)=>
      n+(strFromU8(data).match(/\/(?:audio|video|media|image|thumbnail|font)["']/gu)?.length??0),0);
    if(!count)continue;
    const z=unzipSync(input),b=open(filename,input);
    try{
      const items=b.ast().workbook.extensions?.media?.items??[];
      assert.equal(items.length,count,filename);
      const record={filename,sha256:sha(input),resources:[]};
      for(const item of items){
        evidence.roles[item.role]=(evidence.roles[item.role]??0)+1;
        assert.equal(item.external,false,filename);
        const data=z[item.partPath];
        if(item.role==='thumbnail')assert.equal(thumbnail(b).base64,Buffer.from(data).toString('base64'));
        if(item.role==='audio')assert.equal(item.issue,'unsupported-audio-owner');
        if(item.role==='image')assert.equal(item.issue,filename.startsWith('xlsx-64-')?'unsupported-image-owner':undefined,filename);
        record.resources.push({...item,size:data.length,sha256:sha(data)});
      }
      touch(b);
      record.outputs=recheck(b,(copy,parts)=>{
        assert.deepEqual(copy.ast().workbook.extensions.media.items,items,filename);
        for(const item of items){
          assert.deepEqual(parts[item.partPath],z[item.partPath],filename);
          if(item.role==='thumbnail')assert.equal(thumbnail(copy).base64,Buffer.from(z[item.partPath]).toString('base64'));
        }
      },filename);
      evidence.samples.push(record);
    }finally{b.close()}
  }
  assert.deepEqual(evidence.roles,{audio:9,image:14,thumbnail:5});
  assert.equal(evidence.samples.length,23);
});
after(()=>{assert.equal(evidence.cases.length,cases);writeFileSync(join(output,'report.json'),JSON.stringify(evidence,null,2)+'\n')});
