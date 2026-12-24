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
import { installed, buildId, documentCheck } from '../document-check.mjs';
const checkFiles = documentCheck('docx', 'story-relink');
// D108. Relinking one even header must not discard another variant's
// relationship, a separate part's edge, or a reference in an extension.
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync,mkdirSync} from 'node:fs';
import { join } from 'node:path';
import {createHash} from 'node:crypto';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');

const name='docx-69-tidal-intake-headers.docx';
const file=join(checkFiles.fixtures,name);
const out=checkFiles.output;
mkdirSync(out,{recursive:true});
const hash=b=>createHash('sha256').update(b).digest('hex');
const source=readFileSync(file),build=()=>buildId();
const audit={build:build(),name,source:hash(source),cases:[]};
const original=unzipSync(source),main='word/document.xml',rels='word/_rels/document.xml.rels';
const local='word/header4.xml',edges='word/_rels/header4.xml.rels',types='[Content_Types].xml';
const id='rDetached';
const relationship=ref=>'<Relationship Id="'+ref+'" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header4.xml"/>';
const reference=(kind,ref)=>'<w:headerReference w:type="'+kind+'" r:id="'+ref+'"/>';
const alt='rAlias',extra='word/_rels/header1.xml.rels';
const copy=(n,b)=>{const path=join(out,n+'.docx');writeFileSync(path,b);return readFileSync(path)};
for(const test of ['private','ordinary-link','same-reference','other-relationship','other-owner','unknown-extension']){
  const keepId=test==='ordinary-link'||test==='same-reference'||test==='unknown-extension';
  const keepPart=test!=='private';
  const parts={...original};
  let doc=strFromU8(parts[main]);
  const independent=reference('even',id)
    +(test==='same-reference'?reference('default',id):test==='other-relationship'?reference('default',alt):'');
  const pos=doc.lastIndexOf('<w:sectPr>')+'<w:sectPr>'.length;
  doc=doc.slice(0,pos)+independent+doc.slice(pos);
  if(test==='unknown-extension'){
    doc=doc.replace('<w:document ','<w:document xmlns:x="urn:fixture:story" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="x" ')
      .replace('<w:body>','<w:body><x:keep x:ref="'+id+'"/>');
  }
  if(test==='other-owner'){
    parts[extra]=strToU8('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      +'<Relationship Id="other" Type="urn:fixture:alias" Target="header4.xml"/></Relationships>');
  }
  parts[main]=strToU8(doc);
  parts[local]=strToU8(strFromU8(parts['word/header2.xml']).replace('even readings','Independent'));
  parts[edges]=parts['word/_rels/header2.xml.rels'];
  parts[types]=strToU8(strFromU8(parts[types]).replace('</Types>','<Override PartName="/'+local+'" '
    +'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/></Types>'));
  parts[rels]=strToU8(strFromU8(parts[rels]).replace('</Relationships>',relationship(id)
    +(test==='other-relationship'?relationship(alt):'')+'</Relationships>'));
  const initial=copy(test+'-input',zipSync(parts));
  const session=open(name,initial);
  const section=s=>s.ast().word.sections[1],slot=(s,type)=>section(s).headers.find(h=>h.type===type);
  assert.equal(slot(session,'even').partPath,local);
  assert.equal(slot(session,'even').inherited??false,false);
  const before=session.ast();
  const receipt=session.apply({kind:'word.editPageStory',sectionId:section(session).id,story:'header',type:'even',action:'link',
    ...test==='ordinary-link'?{}:{discardDetached:true}});
  assert.equal(receipt.changed,true);
  const changed=session.ast();
  const check=s=>{
    assert.equal(slot(s,'even').partPath,'word/header2.xml');
    assert.equal(slot(s,'even').inherited,true);
    if(test==='same-reference'||test==='other-relationship')assert.equal(slot(s,'default').partPath,local);
    const b=unzipSync(s.serialize());
    const relationships=strFromU8(b[rels]);
    assert.equal(relationships.includes('Id="'+id+'"'),keepId);
    assert.equal(relationships.includes('Id="'+alt+'"'),test==='other-relationship');
    assert.equal(!!b[local],keepPart);
    assert.equal(!!b[edges],keepPart);
    assert.equal(strFromU8(b[types]).includes('PartName="/'+local+'"'),keepPart);
    if(keepPart)for(const path of [local,edges])assert.deepEqual(b[path],parts[path]);
    if(test==='unknown-extension')assert.ok(strFromU8(b[main]).includes('x:ref="'+id+'"'));
    if(test==='other-owner')assert.deepEqual(b[extra],parts[extra]);
    for(const path of Object.keys(original))if(![main,rels,types].includes(path))assert.deepEqual(b[path],original[path]);
  };
  check(session);
  assert.ok(session.undo());assert.equal(session.ast(),before);assert.deepEqual(session.serialize(),initial);
  assert.ok(session.redo());assert.equal(session.ast(),changed);check(session);
  const saved=copy(test,session.save());session.close();
  const cold=open(name,saved);check(cold);assert.deepEqual(cold.save(),saved);cold.close();
  audit.cases.push({test,keepId,keepPart,input:hash(initial),saved:hash(saved),undo:true,redo:true,reopened:true});
  console.log(test,'OK');
}

// Delete in one section only, with inherited stories on both sides.
// Also verify a locked/no-PAGE section never forks new variants.
audit.scope=[];
for(const mode of ['first','inherited','shared','locked','empty']){
  const parts={...original};
  if(mode==='shared'){
    const xml=strFromU8(parts[main]);
    const offset=xml.lastIndexOf('<w:sectPr>')+'<w:sectPr>'.length;
    parts[main]=strToU8(xml.slice(0,offset)+reference('even','rEven')+xml.slice(offset));
  }
  for(const path of ['word/header1.xml','word/header2.xml','word/header3.xml']){
    if(mode==='empty')parts[path]=strToU8(strFromU8(parts[path]).replace(' PAGE ',' NUMPAGES '));
    if(mode==='locked'||path==='word/header1.xml')
      parts[path]=strToU8(strFromU8(parts[path]).replace('w:instr=" PAGE "','w:instr=" PAGE " w:fldLock="true"'));
  }
  const initial=copy('scope-'+mode+'-input',zipSync(parts));
  const session=open(name,initial);
  const target=mode==='first'?0:1;
  const before=session.ast(),state=session.state();
  const command={kind:'word.editPageStory',sectionId:before.word.sections[target].id,story:'header',type:'even',action:'deletePageNumbers',scope:'section'};
  if(mode==='locked'||mode==='empty'){
    assert.throws(()=>session.apply(command),/本节中没有可移除的 PAGE/u);
    assert.equal(session.ast(),before);assert.deepEqual(session.state(),state);assert.deepEqual(session.serialize(),initial);
    session.close();
    audit.scope.push({mode,untouched:hash(initial)});
    console.log(mode,'no write OK');continue;
  }
  const check=s=>{
    const b=unzipSync(s.serialize());
    const sections=s.ast().word.sections;
    const expected=[];
    for(const type of ['first','even','default']){
      const pair=sections.map(section=>section.headers.find(a=>a.type===type));
      assert.equal(pair[0].partPath===pair[1].partPath,type==='first');
      for(const [i,h] of pair.entries()){
        const prior=before.word.sections[i].headers.find(a=>a.type===type);
        const native=strFromU8(b[h.partPath]);
        const changed=i===target&&type!=='first';
        assert.equal(/\bPAGE\b/u.test(native),!changed);
        if(!changed)assert.deepEqual(b[h.partPath],parts[prior.partPath]);
        if(type==='first')assert.equal(h.inherited,prior.inherited);
        if(type==='even'){
          assert.ok(native.includes('r:id="rGate"'));
          assert.deepEqual(b['word/_rels/'+h.partPath.slice(5)+'.rels'],parts['word/_rels/header2.xml.rels']);
        }
        expected.push({i,type,path:h.partPath,changed});
      }
    }
    return expected;
  };
  assert.ok(session.apply(command).changed);
  const changed=session.ast(),checked=check(session);
  assert.ok(session.undo());assert.equal(session.ast(),before);assert.deepEqual(session.serialize(),initial);
  assert.ok(session.redo());assert.equal(session.ast(),changed);assert.deepEqual(check(session),checked);
  const saved=copy('scope-'+mode,session.save());session.close();
  const cold=open(name,saved);assert.deepEqual(check(cold),checked);
  const previous=cold.state(),current=cold.ast();
  assert.throws(()=>cold.apply(command),/本节中没有可移除的 PAGE/u);
  assert.equal(cold.ast(),current);assert.deepEqual(cold.state(),previous);assert.deepEqual(cold.save(),saved);cold.close();
  audit.scope.push({mode,checked,input:hash(initial),saved:hash(saved),undo:true,redo:true,reopened:true,repeatNoWrite:true});
  console.log(mode,'scope OK');
}

// A first-page picture belongs to the local story. Explicitly discarding
// that story must retire just its last private resource, in either compiler.
const {compileDocxArchive}=await installed('growth.document.docx/dist/engine/docxRuntime/compiler/package.js');
const {readDocxArchive}=await installed('growth.document.docx/dist/engine/docxRuntime/opc/archiveLimits.js');
const fileName='docx-72-berth-route.png', pictureFile=join(checkFiles.fixtures,fileName);
const image=readFileSync(pictureFile), media='word/media/'+fileName;
const picture={fileName,mimeType:'image/png',width:68,height:36,base64:image.toString('base64')};
audit.images=[];
for(const mode of ['private','clear','footer','plain-link','shared-picture','other-owner','old-orphan','nested-owner']){
  const story=mode==='footer'?'footer':'header',sectionId='word:section:1';
  const base={kind:'word.editPageStory',sectionId,story,type:'first'};
  const seed=open(name,source);
  assert.ok(seed.apply({...base,action:'independent'}).changed);
  const draw={...base,action:'decorate',paragraph:0,picture};
  assert.ok(seed.apply(draw).changed);
  if(mode==='shared-picture')assert.ok(seed.apply({...draw,sectionId:'word:section:0'}).changed);
  const owner=seed.ast().word.sections[1][story+'s'].find(h=>h.type==='first').partPath;
  const ownerRels='word/_rels/'+owner.slice(5)+'.rels';
  const entries=unzipSync(seed.save());seed.close();
  assert.equal(hash(entries[media]),hash(image));
  assert.ok(strFromU8(entries[ownerRels]).includes('media/'+fileName));
  const old='word/archive/'+fileName, child='word/media/_rels/'+fileName+'.rels';
  if(mode==='old-orphan')entries[old]=entries[media];
  if(mode==='other-owner'||mode==='nested-owner'){
    entries[mode==='other-owner'?extra:child]=strToU8('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      +'<Relationship Id="rAlias" Type="urn:fixture:retain" Target="'+(mode==='other-owner'?'media/'+fileName+'#view':'../header1.xml')+'"/></Relationships>');
  }
  const input=copy('image-'+mode+'-input',zipSync(entries));
  const s=open(name,input),before=s.ast();
  const command=mode==='clear'?{...base,action:'clearStory'}:{...base,action:'link',...(mode==='plain-link'?{}:{discardDetached:true})};
  assert.ok(s.apply(command).changed);
  const after=s.ast(),keep=mode==='plain-link',keepMedia=keep||['shared-picture','other-owner','nested-owner'].includes(mode);
  const check=bytes=>{
    const parts=unzipSync(bytes);
    for(const p of [owner,ownerRels])assert.equal(!!parts[p],keep,p);
    assert.equal(!!parts[media],keepMedia,mode);
    if(keepMedia)assert.equal(hash(parts[media]),hash(image));
    if(mode==='old-orphan')assert.equal(hash(parts[old]),hash(image));
    if(mode==='other-owner'||mode==='nested-owner'){
      const retained=mode==='other-owner'?extra:child;
      assert.ok(strFromU8(parts[retained]).includes('urn:fixture:retain'));
    }
  };
  check(s.serialize());
  assert.ok(s.undo());assert.equal(s.ast(),before);assert.deepEqual(s.serialize(),input);
  assert.ok(s.redo());assert.equal(s.ast(),after);
  const compressed=new Map(),initial=readDocxArchive(input,undefined,undefined,(p,r)=>compressed.set(p,r));
  const results={};
  for(const compiler of ['incremental','full']){
    const bytes=compileDocxArchive(after,s.entries(),compiler,{entries:initial,compressed});
    check(bytes);
    const cold=open(name,bytes);check(cold.save());cold.close();
    results[compiler]=hash(bytes);
  }
  const saved=copy('image-'+mode,s.save());check(saved);s.close();
  audit.images.push({mode,owner,keep,keepMedia,input:hash(input),saved:hash(saved),...results});
  console.log('image',mode,'OK');
}
assert.equal(hash(readFileSync(pictureFile)),hash(image));

assert.equal(hash(readFileSync(file)),audit.source);
assert.equal(build(),audit.build);
writeFileSync(join(out,'story-relink.json'),JSON.stringify(audit,null,2)+'\n');
