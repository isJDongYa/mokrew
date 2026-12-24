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
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {test} from 'node:test';
import {unzipSync} from 'fflate';
import {open,select,sha,source,missing} from '../docx-session-command.mjs';
import {main,links,replace,link,archive,relation} from '../docx-linked-settings.mjs';
import {register,attachments,metadata,withMedia,attributes,printer,wave,alias,types,printerMime,characteristics,alternate} from '../docx-shared-resources.mjs';

const added='Shared resource audit';
const command={kind:'word.insertParagraph',text:added};
const invalid=[{kind:'word.setParagraph',paragraphId:missing,runs:[{text:'denied'}]}];
const hosts=['rEmbedSheet','rRemoteSheet','rOpaqueCapsule','printer','wave','movie','misnamed'];
const modes=['Internal','External','Internal','Internal','Internal','External','Internal'];
const retained=[printer,wave,alias,'word/media/image1.png','word/embeddings/river-reading.xlsx','word/embeddings/archive-report.bin'];
function mediaState(attachments){
  assert.deepEqual(attachments.map(a=>a.id),hosts);
  assert.deepEqual(attachments.map(a=>a.targetMode),modes);
  const declared=attachments.map(a=>a.contentType);
  assert.equal(declared[3],printerMime);
  assert.equal(declared[4],'audio/wav');
  assert.equal(declared[6],'text/plain');
  assert.deepEqual(attachments.filter(a=>a.diagnostic).map(a=>[a.id,a.diagnostic]),[['misnamed','unexpected-content-type']]);
}
function inspect(ast,objects){
  const aux=ast.container.auxiliary;
  if(objects){
    mediaState(aux.attachments);
    const drawing=ast.word.blocks.find(b=>b.drawingKind==='embedded-object');
    assert.deepEqual([drawing.programId,drawing.objectResourceId,drawing.previewResourceId],
      ['Word.Document.8',retained.at(-1),retained[3]]);
  }else{
    assert.deepEqual(aux.characteristics.map(c=>c.relation),['ge','eq','le','gt','lt']);
    assert.equal(aux.characteristics[0].vocabulary,'urn:canal:inspection');
    assert.equal(aux.characteristics[2].value,'0');
    assert.equal(aux.subdocuments[0].targetMode,'External');
    assert.equal(aux.subdocuments[1].targetMode,undefined);
  }
}
for(const [label,id,derive] of [
  ['table','D076',metadata],['schema','D076',bytes=>metadata(bytes,characteristics)],['media','D073',withMedia],
]){
  const objects=label==='media';
  select('shared-resources',id,label,s=>{
    inspect(s.ast(),objects);
    return {archive:true,command,invalid,parts:[main],
      async read({query,w}){
        const part=async (id,offset=0,limit=80)=>(await query('package',{id,offset,limit})).part;
        const p=await part(main);
        const refs=p.relationshipFields.items;
        const edits=w.blocks.filter(b=>b.text===added).length;
        if(objects){
          const items=[];
          for(let offset=0;offset!==undefined;){
            const view=(await part(main,offset,2)).attachments;
            assert.equal(view.offset,offset);assert.equal(view.total,7);
            items.push(...view.items);
            offset=view.nextOffset;
          }
          assert.deepEqual(items,p.attachments.items);
          mediaState(items);
          for(const item of items.filter(v=>v.targetMode==='External')){
            assert.equal(item.contentType,undefined);assert.equal(item.targetPart,undefined);
            assert.equal(item.target,undefined);
          }
          const linked=refs.filter(x=>hosts.slice(3).includes(x.id));
          assert.deepEqual(linked.map(x=>[x.expected,x.state]),['audio','video','video','printerSettings'].map(k=>[k,'bound']));
          return {edits,items,linked};
        }
        const char=(await part(attributes)).propertyValues;
        assert.equal(char.issueCount,0);assert.equal(char.kind,'characteristics');
        assert.equal(char.items[0].namespace,label==='schema'?characteristics:alternate);
        assert.deepEqual(char.items.slice(1).map(x=>x.attributes.relation),['ge','eq','le','gt','lt']);
        assert.equal((await part('docProps/app.xml')).propertyValues.kind,'extended');
        const values=p.sharedValues.items;
        const language=values.filter(f=>f.type==='ST_Lang').map(f=>f.raw);
        assert.deepEqual(language,['en-CA','zh-Hant-TW','ar-EG']);
        const sizes=values.filter(f=>f.unit).map(f=>[f.raw,f.unit,f.status]);
        assert.deepEqual(sizes.slice(0,3),[['2.54cm','cm','valid'],['720','twip','valid'],['-3pt','pt','valid']]);
        const bound=refs.filter(f=>f.owner==='subDoc/@id');
        assert.deepEqual(bound.map(f=>f.state),['bound','unresolved']);
        return {edits,language,sizes,bound,values:char.items.map(f=>f.attributes)};
      },
      verify(a,b){
        assert.equal(a.value.edits,0);
        assert.deepEqual(b.value,{...a.value,edits:1});
        inspect(a.ast,objects);inspect(b.ast,objects);
        return b.value;
      },
      full(ast){
        inspect(ast,objects);assert.equal(ast.word.blocks.filter(b=>b.text===added).length,1);
      },
      inspect(bytes,source,mode){
        const files=unzipSync(bytes),original=unzipSync(source),hashes={};
        for(const path of objects?retained:[attributes,'docProps/app.xml']){
          if(mode!=='full'||!path.endsWith('.xml'))assert.deepEqual(files[path],original[path],path);
          hashes[path]=sha(files[path]);
        }
        return hashes;
      },
    };
  },derive);
}

function control(name,derive,change,verify){
  const input=unzipSync(derive(readFileSync(join(source,name))));
  change(input);
  const session=open(name,archive(input));
  try{
    const check=s=>verify(s.ast().container.auxiliary,s.read({scope:'package',id:main,limit:100}).word.part);
    check(session);
    assert.ok(session.apply(command).changed);
    check(session);assert.ok(session.undo());check(session);
    assert.ok(session.redo());check(session);
    const bytes=session.save(),saved=unzipSync(bytes);
    for(const [path,item] of Object.entries(input))if(path!==main)assert.deepEqual(saved[path],item,path);
    const cold=open(name,bytes);
    try{check(cold)}finally{cold.close()}
  }finally{session.close()}
}
test('An attribute or root with the same local name must not cross metadata vocabularies',()=>{
  for(const [before,after] of [
    [alternate,'urn:other'],
    [' xmlns="'+alternate+'"',''],
  ])control(register,metadata,p=>replace(p,attributes,before,after),aux=>assert.deepEqual(aux.characteristics,[]));
  for(const [before,after] of [
    ['name="Ledger"','xmlns:x="urn:q" x:name="Ledger"'],
    ['relation="le"','relation="arbitrary"'],
    ['<characteristic name="Ledger"','<characteristic xmlns="urn:q" name="Ledger"'],
  ])control(register,metadata,p=>replace(p,attributes,before,after),aux=>{
    assert.deepEqual(aux.characteristics.map(row=>row.relation),['ge','eq','gt','lt']);
  });
  control(register,metadata,p=>replace(p,main,'r:id="rGateChapter"','xmlns:u="urn:run" u:id="rGateChapter"'),(aux,part)=>{
    assert.equal(aux.subdocuments[0].targetMode,undefined);
    assert.ok(part.relationshipFields.items.some(v=>v.owner==='subDoc/@id'&&v.state==='absent'));
  });
  control(register,metadata,p=>replace(p,types,'</Types>','<Override PartName="/'+attributes+
    '" ContentType="text/plain"/></Types>'),aux=>assert.deepEqual(aux.characteristics,[]));
});
test('Printer targets are internal and media bytes do not acquire a type from their path',()=>{
  const asset=(aux,id)=>aux.attachments.find(row=>row.id===id);
  control(attachments,withMedia,p=>replace(p,links,'Target="passive/queue.dat" TargetMode="Internal"',
    'Target="https://example.invalid/queue.dat" TargetMode="External"'),aux=>{
      assert.equal(asset(aux,'printer').diagnostic,'external-internal-part');
      assert.equal(asset(aux,'printer').targetPart,undefined);
    });
  control(attachments,withMedia,p=>replace(p,links,relation+'/printerSettings',relation+'/image'),(aux,part)=>{
    assert.equal(asset(aux,'printer'),undefined);
    assert.equal(part.relationshipFields.items.find(f=>f.id==='printer').state,'wrong-type');
  });
  control(attachments,withMedia,p=>replace(p,types,printerMime,'application/octet-stream'),
    aux=>assert.equal(asset(aux,'printer').diagnostic,'unexpected-content-type'));
  control(attachments,withMedia,p=>{delete p[wave]},aux=>assert.equal(asset(aux,'wave').diagnostic,'missing-target'));
  control(attachments,withMedia,p=>replace(p,types,'<Override PartName="/'+alias+'" ContentType="text/plain"/>',''),aux=>{
    assert.equal(asset(aux,'misnamed').contentType,undefined);
    assert.equal(asset(aux,'misnamed').diagnostic,'undeclared-content-type');
  });
});

test('A passive control is kept as an internal resource without a runtime',()=>{
  for(const external of [false,true])control(attachments,withMedia,p=>{
    replace(p,main,/<o:OLEObject [^>]+\/>/u,'<w:control w:name="Inspection" w:shapeid="archive-capsule-preview" r:id="offline"/>');
    replace(p,links,'</Relationships>',link('offline',relation+'/control',
      external?'https://example.invalid/descriptor.xml':'passive/descriptor.xml',external)+'</Relationships>');
    if(!external)p['word/passive/descriptor.xml']=new TextEncoder().encode('<label xmlns="urn:local:passive">Inspection</label>');
  },(aux,part)=>{
    const info=aux.attachments.find(a=>a.id==='offline');
    assert.equal(info.kind,'control');
    assert.equal(info.diagnostic,external?'external-internal-part':undefined);
    assert.equal(info.targetPart,external?undefined:'word/passive/descriptor.xml');
    assert.equal(part.relationshipFields.items.find(f=>f.id==='offline').expected,'control');
  });
});
