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
import { installed } from './document-check.mjs';
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {SaxesParser} from 'saxes';
const { compileDocxArchive } = await installed('growth.document.docx/dist/engine/docxRuntime/compiler/package.js');
const { originalDocxXmlPartBytes } = await installed('growth.document.docx/dist/engine/docxRuntime/ast/xmlPart.js');
const hash=b=>createHash('sha256').update(b).digest('hex');

export const copy=resources=>new Map(Array.from(resources,([path,data])=>[path,Buffer.from(data)]));
const manifest=resources=>hash(JSON.stringify(Array.from(resources,([path,data])=>[path,hash(data)]).sort(([a],[b])=>a.localeCompare(b))));
export function capture(s){
  const ast=s.ast(),revision=s.state().revision,resources=new Map();
  assert.ok(Object.isFrozen(ast));
  const xml=new Map(ast.xmlParts.map(part=>[part.path,part]));
  // No workbook edit is part of these scenarios; never feed a regenerated
  // child workbook back into a parent compilation.
  assert.ok(!ast.embeddedWorkbooks?.some(w=>w.seed||w.changes.length));
  for(const {path} of ast.container.parts){
    const part=xml.get(path);
    if(part?.modified)continue;
    const data=part?originalDocxXmlPartBytes(part):s.readPart(path);
    assert.ok(data,'missing input bytes '+path);
    resources.set(path,Buffer.from(data));
  }
  assert.equal(s.ast(),ast);
  assert.equal(s.state().revision,revision);
  return {ast,revision,resources,xml};
}
export function independent(captured){
  const {ast,resources}=captured;
  const snapshot=manifest(resources);
  const inputs=Array.from({length:4},()=>copy(resources));
  const orders=['incremental','full','full','incremental'];
  const bytes={};
  const hashes=orders.map((mode,i)=>{
    const input=inputs[i];
    assert.equal(manifest(input),snapshot);
    const compiled=compileDocxArchive(ast,input,mode);
    assert.equal(manifest(input),snapshot);
    if(bytes[mode]){
      assert.equal(hash(compiled),hash(bytes[mode]),mode+' depends on the compiler order');
    }else bytes[mode]=compiled;
    return hash(compiled);
  });
  assert.equal(manifest(resources),snapshot);
  return {snapshot,orders,hashes,bytes};
}

// Independent Saxes reader. Compare node order, qualified and expanded names,
// namespace scopes, exact whitespace, comments, PI and CDATA with the XML AST.
function fingerprint(){
  const digest=createHash('sha256');
  return {
    add:(...row)=>digest.update(JSON.stringify(row)+'\n'),
    start:(name,uri,attrs)=>digest.update(JSON.stringify(['+',name,uri,
      attrs.sort(([a],[b])=>a<b?-1:a>b?1:0)])+'\n'),
    end:()=>digest.digest('hex'),
  };
}
export function xmlDigest(bytes){
  const d=fingerprint(),p=new SaxesParser({xmlns:true});
  p.on('opentag',n=>d.start(n.name,n.uri,Object.values(n.attributes).map(a=>[a.name,a.uri,a.value])));
  p.on('closetag',n=>d.add('-',n.name));
  p.on('processinginstruction',n=>d.add('processing-instruction',n.target,n.body));
  for(const k of ['comment','text','cdata','doctype'])p.on(k,v=>d.add(k,v));
  const encoding=bytes[0]===254||bytes[0]===0?'utf-16be':bytes[0]===255||bytes[1]===0?'utf-16le':'utf-8';
  p.write(new TextDecoder(encoding,{fatal:true}).decode(bytes)).close();
  return d.end();
}
export function astDigest(xml){
  const d=fingerprint();
  const visit=node=>{
    if(node.kind==='element'){
      d.start(node.name.qualifiedName,node.name.namespaceUri,node.attributes.map(a=>[a.name.qualifiedName,a.name.namespaceUri,a.value]));
      for(const child of node.children)visit(child);
      d.add('-',node.name.qualifiedName);
    }else if(node.kind==='processing-instruction')d.add(node.kind,node.target,node.value);
    else if(node.kind!=='text'||node.value)d.add(node.kind,node.value);
  };
  for(const node of xml.children)visit(node);
  return d.end();
}
