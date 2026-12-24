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
import {readFileSync} from 'node:fs';
import {basename,join} from 'node:path';
import {createHash} from 'node:crypto';
import {SaxesParser} from 'saxes';
const { OOXML_NAMESPACE: ns,SUPPORTED_DOCX_NAMESPACES: app } = await installed('document/dist/opc/ooxml/namespaces.js');
const { ooxmlSchemaProfile } = await installed('document/dist/opc/ooxml/schemaValidation.js');

export const sha=data=>createHash('sha256').update(data).digest('hex');
const digest=value=>sha(JSON.stringify(value));
export function samples(root,manifest){
  const rows=JSON.parse(readFileSync(manifest)).runs.filter(row=>['end','edit'].includes(row.step));
  assert.equal(rows.length,150);
  assert.equal(digest(rows.map(({id,name,hash,main,family,step})=>[id,name,hash,main,family,step])),
    '469a742ece925ef429f8946b9c178069c8d28a6ffc2a081c99087825d6686946');
  return rows.map(({id,name,hash,main,family,step})=>{
    assert.equal(name,basename(name));
    const read=()=>{
      const bytes=readFileSync(join(root,'__echoink_document_fixtures__','docx',name));
      assert.equal(sha(bytes),hash,id);
      return bytes;
    };
    return {id,name,hash,main,family,blocked:step==='edit',read};
  });
}

const word=new Set([ns.wordprocessingml,ns.strictWordprocessingml]);
const drawings=new Set([ns.drawingml,ns.strictDrawingml]);
const indexed=new Set(['p','tr','tc','tbl']);
const key=n=>[n.uri,n.local];
const sorted=xs=>xs.sort((a,b)=>JSON.stringify(a).localeCompare(JSON.stringify(b)));
const identifier=(a,node)=>word.has(node.uri)&&(
  a.uri===ns.word2010&&['paraId','textId'].includes(a.local)&&['p','tr'].includes(node.local)||
  a.uri===ns.mokrewWordIdentifiers&&a.local==='id'&&indexed.has(node.local));
const extension=(node,parent)=>drawings.has(node.uri)&&(
  ['graphicData','extLst'].includes(node.local)||node.local==='ext'&&parent?.list);
const markers=new Set(['compat','compatSetting','numPr','numId','sectPr','num','abstractNum']);
const xmlText=bytes=>new TextDecoder(bytes[0]===254||bytes[0]===0?'utf-16be':bytes[0]===255||bytes[1]===0?'utf-16le':'utf-8',
  {fatal:true}).decode(bytes);

// Read the original XML. No MCE projection, including when the namespace is unknown to the reader.
export function inspectPart(bytes,family){
  const profile=ooxmlSchemaProfile(family).namespaces;
  const parser=new SaxesParser({xmlns:true});
  const contexts=[],declarations=[],uses=new Map(),identity=[],payloads=[],hosts=[];
  const unknown=u=>!!u&&!profile.has(u)&&u!==ns.markupCompatibility;
  const use=(uri,name,type,ignored)=>{
    const k=JSON.stringify([uri,name,type]);
    const row=uses.get(k)??{uri,name,type,known:app.has(uri),count:0,ignorable:0};
    row.count++;
    if(ignored.has(uri))row.ignorable++;
    uses.set(k,row);
  };
  let root,compatibility=0;
  const positions={p:0,tr:0,tc:0,tbl:0};
  parser.on('opentag',node=>{
    const attrs=Object.values(node.attributes),parent=contexts.at(-1);
    const tag=key(node),ignorable=attrs.find(a=>a.uri===ns.markupCompatibility&&a.local==='Ignorable');
    let ignored=parent?.ignored??new Set();
    if(ignorable){
      const declared=ignorable.value.trim().split(/\s+/u).filter(Boolean).map(prefix=>{
        const uri=parser.resolve(prefix);
        assert.ok(uri,'unbound Ignorable prefix '+prefix);
        return [prefix,uri];
      });
      declarations.push({host:tag,declared});
      ignored=new Set([...ignored,...declared.map(([,uri])=>uri)]);
    }
    if(!root)root=tag;
    if(unknown(node.uri))use(node.uri,node.local,'element',ignored);
    if(word.has(node.uri)&&indexed.has(node.local))positions[node.local]++;
    const identityAttrs=attrs.filter(a=>identifier(a,node));
    if(identityAttrs.length)identity.push([node.local+positions[node.local],node.local,
      sorted(identityAttrs.map(a=>[a.local,a.value,ignored.has(a.uri)]))]);
    const extensionAttrs=[];
    for(const a of attrs){
      if(!unknown(a.uri)&&a.uri!==ns.markupCompatibility)continue;
      if(a===ignorable||identifier(a,node))continue;
      use(a.uri,a.local,'attribute',ignored);
      extensionAttrs.push([...key(a),a.value]);
    }
    const isHost=extension(node,parent)&&node.local!=='extLst';
    if(isHost){
      const host={parent:parent?.tag,element:tag,uri:node.attributes.uri?.value,children:[]};
      hosts.push(host);
    }
    if(parent?.host)parent.host.children.push({name:tag,known:app.has(node.uri)});
    if(node.uri===ns.markupCompatibility)compatibility++;
    // Include the content of every extension, MC branch and the compatibility, numbering and section properties.
    const first=!parent?.items && (unknown(node.uri)||extension(node,parent)||node.uri===ns.markupCompatibility||
      word.has(node.uri)&&markers.has(node.local));
    const items=first?[]:parent?.items;
    if(items){
      const ordinary=attrs.filter(a=>a.uri!==ns.xmlns&&a!==ignorable&&!identifier(a,node));
      items.push(['+',...tag,sorted(ordinary.map(a=>[...key(a),a.value]))]);
    }else if(extensionAttrs.length)payloads.push([tag,digest(sorted(extensionAttrs))]);
    contexts.push({ignored,items,first,tag,list:node.local==='extLst',host:isHost?hosts.at(-1):undefined});
  });
  parser.on('closetag',node=>{
    const {first,items}=contexts.pop();
    if(!items)return;
    items.push(['-',...key(node)]);
    if(first)payloads.push([key(node),digest(items)]);
  });
  for(const event of ['comment','text','cdata','processinginstruction'])
    parser.on(event,value=>contexts.at(-1)?.items?.push([event,value]));
  parser.write(xmlText(bytes)).close();
  return {root,known:app.has(root[0]),schema:profile.has(root[0]),compatibility,positions,identity,
    declarations,uses:[...uses.values()],hosts,payloads};
}

export function assertPreserved(before,now,stage){
  for(const field of ['root','hosts','uses','payloads','compatibility'])assert.deepEqual(now[field],before[field],stage+' '+field);
  for(const {host,declared} of before.declarations){
    const kept=now.declarations.some(d=>JSON.stringify(d.host)===JSON.stringify(host)&&declared.every(([prefix,uri])=>
      d.declared.some(([p,u])=>p===prefix&&u===uri)));
    assert.ok(kept,stage+' Ignorable');
  }
  const byIndex=new Map(now.identity.map(row=>[row[0],row]));
  for(const [position,kind,attrs] of before.identity){
    const row=byIndex.get(position);
    assert.equal(row?.[1],kind,stage+' original paragraph');
    for(const [name,value,ignored] of attrs){
      const attr=row[2].find(([n])=>n===name);
      if(kind==='p'&&name==='paraId'&&/^[89A-F][0-9A-F]{7}$/iu.test(value)){
        assert.equal(attr,undefined,stage+' out-of-range native ID');
        assert.deepEqual(row[2].find(([n])=>n==='id'),['id',value,true],stage+' same address in private namespace');
        continue;
      }
      assert.equal(attr?.[1],value,stage+' '+name);
      if(ignored)assert.ok(attr[2],stage+' Ignorable lost');
    }
  }
  const prev=new Map(before.identity.map(row=>[row[0],row]));
  assert.deepEqual(now.positions,{...before.positions,p:before.positions.p+1},stage+' positions');
  for(const [index,kind,attrs] of now.identity)for(const [name,id,ignored] of attrs){
    if(prev.get(index)?.[2].some(([n])=>n===name))continue;
    assert.ok(ignored,stage+' added '+name+' without Ignorable');
    assert.match(id,kind==='p'||name!=='id'?/^[0-9A-Fa-f]{8}$/u:/^[0-9A-Fa-f]{32}$/u);
  }
  const excess=info=>{
    const ids=info.identity.flatMap(([,kind,attrs])=>attrs.filter(([n])=>n!=='textId').map(([n,v])=>(n==='paraId'||kind==='p'?'p':kind)+v.toUpperCase()));
    return ids.length-new Set(ids).size;
  };
  assert.ok(excess(now)<=excess(before),stage+' duplicate paragraph identifiers');
  return now.identity.length-before.identity.length;
}
