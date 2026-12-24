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
import { buildId, installed } from '../document-check.mjs';
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync,mkdirSync} from 'node:fs';
import {join,resolve} from 'node:path';
const { readOoxmlArchive } = await installed('document/dist/opc/opc/package.js');
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
import {capture,independent,xmlDigest,astDigest} from '../check-docx-compile-inputs.mjs';
import {samples,sha,inspectPart,assertPreserved} from '../docx-extension-records.mjs';

const partsOf=bytes=>Object.fromEntries(readOoxmlArchive(bytes));
const [,,root,manifest,destination]=process.argv;
assert.ok(root&&manifest&&destination,'Expected test1, original corpus manifest and a new folder');
const out=resolve(destination);mkdirSync(out);

const result={tree:buildId(),rows:[],failures:[],extensionHosts:[],byNamespace:Object.create(null),extensions:Object.create(null),opaque:[]};
const marker='Review the extension inventory.';
const change={kind:'word.insertParagraph',text:marker};
const enc=value=>JSON.stringify(value);
const profiles=new Map();
function inventory(id,part,info,relations,original,managed){
  if(!info)return;
  const {root,uses,hosts,known,schema}=info;
  if(hosts.length)result.extensionHosts.push({id,part,hosts});
  if(!schema||uses.length||hosts.length){
    const uri=root[0];
    const inbound=relations.flatMap(r=>r.relationships.filter(x=>x.resolvedTarget===part)
      .map(x=>[r.sourcePart,x.type,x.id]));
    const entry={id,part,root,known,managed,original,inbound,uses,hosts,events:sha(enc(info.payloads))};
    (result.byNamespace[uri]??=[]).push(entry);
    const types=new Set(uses.map(u=>u.uri));
    if(!schema)types.add(uri);
    for(const type of types){
      const fragment={id,part,inbound,original,events:entry.events};
      (result.extensions[type]??=[]).push(fragment);
    }
  }
}
function parse(bytes,sample,path){
  if(!/(\.xml|\.rels|\.vml|\.svg)$/iu.test(path))return;
  const key=sample.family+sha(bytes);
  if(profiles.has(key))return profiles.get(key);
  try{
    const record=inspectPart(bytes,sample.family);
    if(profiles.size<1500)profiles.set(key,record);
    return record;
  }catch(error){
    if(sample.id!=='D074'||path!=='word/import/a48-damaged-receipt.xml')throw error;
    assert.match(error.message,/unclosed tag/iu);
    result.opaque.push({id:sample.id,path,sha256:sha(bytes)});
  }
}

function drawings(session){
  const rows=[];
  for(;;){
    const {offset,total,nextOffset,items}=session.read({scope:'drawings',offset:rows.length,limit:100}).word;
    assert.equal(offset,rows.length);
    rows.push(...items);
    if(nextOffset===undefined){assert.equal(rows.length,total);return rows}
    assert.ok(items.length&&nextOffset===rows.length);
  }
}
function run(sample){
  const {id,hash,name,main,blocked}=sample;
  const original=sample.read(),source=partsOf(original),input=open(name,original);
  const row={id,hash,main,family:sample.family,blocked,parts:[],modes:{}};
  try{
    const ast=input.ast(),state=input.state();
    assert.equal(ast.mainPart.path,main);
    const relations=ast.container.relationshipSets;
    const xml=new Set(ast.xmlParts.map(part=>part.path));
    const projected=drawings(input);
    assert.equal(input.ast(),ast);
    assert.equal(input.state().revision,state.revision);
    row.drawings=projected.length;
    const parsed=new Map();
    const contentTypes=new Map(ast.container.parts.map(({path,contentType})=>[path,contentType]));
    for(const [part,bytes] of Object.entries(source)){
      const info=parse(bytes,sample,part),digest=sha(bytes);
      parsed.set(part,info);
      inventory(id,part,info,relations,digest,xml.has(part));
      row.parts.push({part,contentType:contentTypes.get(part),root:info?.root,digest,managed:xml.has(part)});
    }
    row.relationships=sha(enc(relations));
    const before=parsed.get(main);
    row.identity=before.identity.length;row.declarations=before.declarations;
    row.relocated=before.identity.flatMap(([pos,,attrs])=>attrs.filter(([n,v])=>n==='paraId'&&/^[89A-F]/iu.test(v))
      .map(([,v])=>[pos,v]));
    if(blocked){
      assert.throws(()=>input.apply(change),/signed|protect|受保护|保护|只读/iu);
      assert.equal(input.ast(),ast);assert.equal(input.state().revision,state.revision);
      assert.equal(sha(input.serialize()),hash);
      return row;
    }
    assert.ok(input.apply(change).changed);
    const edited=input.ast();
    assert.ok(input.undo()&&input.ast()===ast);
    assert.ok(input.redo()&&input.ast()===edited);
    const updated=drawings(input);
    if(id==='D150'){
      // No stored paragraph ID in the header. Appending one body paragraph moves
      // the header's synthetic address by one. Require all other properties verbatim.
      const linked=projected.filter(d=>d.partPath==='word/header1.xml');
      assert.equal(linked.length,1);
      assert.equal(linked[0].paragraphId,'word:para:E0000001');
      assert.equal(parsed.get(linked[0].partPath).identity.length,0);
      const expected=projected.map(d=>d===linked[0]?{...d,paragraphId:'word:para:E0000002'}:d);
      assert.deepEqual(updated,expected,id+' header order');
      row.header=[linked[0].paragraphId,expected[projected.indexOf(linked[0])].paragraphId];
    }else assert.deepEqual(updated,projected,id+' after edit');
    const frozen=capture(input);
    assert.deepEqual([...frozen.xml.values()].filter(p=>p.modified).map(p=>p.path),[main]);
    const {bytes,snapshot,orders,hashes}=independent(frozen);
    row.writers={snapshot,orders,hashes};
    // Compare all unprojected events, including comments, whitespace, CDATA,
    // qualified names and namespace scopes, with the actual edited AST.
    const xmlEvents=new Map();
    for(const [part,file] of frozen.xml){
      const expected=astDigest(file.tree);
      if(part!==main)assert.equal(xmlDigest(source[part]),expected,id+' input AST '+part);
      xmlEvents.set(part,expected);
    }
    row.events=Object.fromEntries(xmlEvents);
    for(const [mode,data] of Object.entries(bytes)){
      const label=id+'-'+mode;
      const filename=label+'.docx';
      const records=partsOf(data);
      assert.deepEqual(Object.keys(records).sort(),Object.keys(source).sort(),label+' parts');
      const modeInfo={filename,digest:sha(data),rewritten:[],standalone:[]};
      for(const [part,value] of Object.entries(records)){
        const fingerprint=sha(value),changed=fingerprint!==sha(source[part]);
        const baseline=parsed.get(part);
        if(changed){
          assert.ok(xml.has(part)&&baseline,label+' opaque '+part);
          assert.equal(xmlDigest(value),xmlEvents.get(part),label+' XML events '+part);
          if(part!==main)assert.equal(mode,'full');
          const current=parse(value,sample,part);
          if(part===main){
            modeInfo.added=assertPreserved(baseline,current,label);
            modeInfo.declarations=current.declarations;
          }else assert.deepEqual(current,baseline,label+' '+part);
          modeInfo.rewritten.push([part,fingerprint]);
        }
        if(baseline&&!baseline.schema)modeInfo.standalone.push([part,fingerprint,changed]);
      }
      assert.ok(modeInfo.rewritten.some(([p])=>p===main));
      writeFileSync(join(out,filename),data,{flag:'wx'});
      const cold=open(name,readFileSync(join(out,filename)));
      try{
        assert.deepEqual(cold.ast().container.relationshipSets,relations,label+' relationship graph');
        assert.ok(cold.ast().word.blocks.some(p=>p.text===marker),label+' new paragraph');
        assert.deepEqual(drawings(cold),updated,label+' drawings');
        assert.equal(cold.state().format,'docx');
      }finally{cold.close()}
      row.modes[mode]=modeInfo;
    }
    assert.equal(row.modes.incremental.added,row.modes.full.added);
    assert.equal(input.state().format,'docx');
    return row;
  }finally{input.close();sample.read()}
}
for(const sample of samples(root,manifest)){
  try{
    result.rows.push(run(sample));
    if(result.rows.length%10===0)console.log(sample.id,result.rows.length);
  }catch(error){
    const detail=String(error.stack).slice(0,2000);
    console.error(sample.id,detail.slice(0,460));
    result.failures.push({id:sample.id,detail});
  }
}
writeFileSync(join(out,'inventory.json'),JSON.stringify(result,null,2)+'\n');
assert.deepEqual(result.failures.map(f=>f.id),[]);
assert.deepEqual(result.rows.filter(r=>r.blocked).map(r=>r.id),['D063','D102','D118','D155']);
assert.equal(result.rows.filter(r=>!r.blocked).length,146);
assert.equal(result.opaque.length,1);
assert.equal(result.tree,buildId());
assert.deepEqual(result.rows.filter(row=>row.relocated.length).map(row=>[row.id,row.relocated.length]),
  [['D018',7],['D019',7]]);
const allHosts=result.extensionHosts.flatMap(({hosts})=>hosts);
assert.equal(allHosts.filter(h=>h.element[1]==='graphicData').length,182);
assert.equal(allHosts.filter(h=>h.element[1]==='ext').length,3);
assert.ok(allHosts.every(h=>h.uri&&h.children.length));
const groups=Object.entries(result.extensions);
for(const [id,part,relationship,namespaceHash] of [
  ['D020','word/document.xml','officeDocument','cee3fffe2aa0857bc39ce2f91e2c46447ed2d3056909558c407a0f311c0260bb'],
  ['D020','fieldNotes/east-survey.xml','customXml','cee3fffe2aa0857bc39ce2f91e2c46447ed2d3056909558c407a0f311c0260bb'],
  ['D020','fieldNotes/west-survey.xml','customXml','cee3fffe2aa0857bc39ce2f91e2c46447ed2d3056909558c407a0f311c0260bb'],
  ['D109','customXml/tidal-ink.xml','customXml','731dc30c358736c6b003463aa873fcc08f1b045138e56362bcd93b0650aa388d'],
  ['D140','docMetadata/LabelInfo.xml','classificationlabels','ccdf56026f8a8d193d7d59d096523664123e79b7a752dc374ea8dcf8ce37e2c4'],
  ['D147','customXml/item1.xml','customXml','cbd5b1e2356345174105f34ecf1f43a612cd20723e1f114d0d5a6f81339f25d7'],
  ['D147','word/settings.xml','settings','cbd5b1e2356345174105f34ecf1f43a612cd20723e1f114d0d5a6f81339f25d7'],
]){
  const group=groups.find(([uri])=>sha(uri)===namespaceHash)?.[1];
  const match=group?.find(entry=>entry.id===id&&entry.part===part);
  assert.ok(match?.inbound.some(([,type])=>type.endsWith('/'+relationship)),id+' '+part);
  const record=result.rows.find(row=>row.id===id);
  assert.ok(!record.blocked);
  assert.equal(record.parts.find(p=>p.part===part).digest,match.original);
}
console.log('Read 150 extension inventories. Verified 146 pairs of independent compiles and 4 denied edits.');
