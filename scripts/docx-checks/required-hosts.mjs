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
import { installed } from '../document-check.mjs';
// AT-02. Every case starts at a declared global WML element. Generate the
// smallest reachable parent context and remove exactly one required attribute.
import assert from 'node:assert/strict';
import {join,resolve} from 'node:path';
import {mkdirSync,writeFileSync} from 'node:fs';
import {sha} from '../docx-edition-inputs.mjs';
import {catalogs,saveReport} from '../docx-declarations.mjs';
const { validateOoxmlSchema } = await installed('document/dist/opc/ooxml/schemaValidation.js');

function graph(w){
  const links=new Map();
  const active=w.nodes.filter(n=>!['schema','simpleType','restriction','annotation','documentation','import'].includes(n.kind));
  const type=t=>w.named.get('complexType:'+t);
  for(const n of active){
    const {kind,attr:a}=n;
    let children=n.children.filter(c=>active.includes(c)&&c.attr.maxOccurs!=='0');
    if(kind==='extension'&&type(a.base))children.unshift(type(a.base));
    if(kind==='element'&&a.type)children=type(a.type)?[type(a.type)]:[];
    if(a.ref&&kind!=='attribute')children=[w.named.get(kind+':'+a.ref)].filter(Boolean);
    links.set(n,children);
  }
  // A shortest mandatory expansion for each node. Optional siblings are
  // skipped. Recursive groups can only appear after a finite base is known.
  const cost=new Map(),minimum=new Map();
  const occurs=n=>n.kind==='attribute'?Number(n.attr.use==='required'):Number(n.attr.minOccurs??1);
  const weight=n=>cost.get(n)??Infinity;
  for(let changed=true;changed;){
    changed=false;
    for(const [node,children] of links){
      const choice=node.kind==='choice';
      if((node.attr.ref&&node.kind!=='attribute'&&!children.length)||node.kind==='any')continue;
      const selected=choice?children.some(c=>!occurs(c))?[]:[...children].sort((a,b)=>weight(a)-weight(b)).slice(0,1)
        :children.flatMap(c=>Array(occurs(c)).fill(c));
      const total=1+selected.reduce((sum,c)=>sum+weight(c),0);
      if(total>=weight(node))continue;
      cost.set(node,total);
      minimum.set(node,selected);
      changed=true;
    }
  }
  // Record the cheapest path including the otherwise optional target.
  const paths=new Map(),queue=[...w.root.children.filter(c=>c.kind==='element'&&c.attr.name!=='txbxContent')];
  for(const n of queue)paths.set(n,{cost:weight(n),steps:[n]});
  for(const n of queue){
    const cur=paths.get(n);
    for(const c of links.get(n)){
      if(!cost.has(c))continue;
      const extra=minimum.get(n).includes(c)?0:n.kind==='choice'?1+weight(c)-weight(n):weight(c);
      const total=cur.cost+extra;
      if(total>=(paths.get(c)?.cost??Infinity))continue;
      paths.set(c,{cost:total,steps:[...cur.steps,c]});
      queue.push(c);
    }
  }
  function children(n,next){
    if(!next||minimum.get(n).includes(next))return minimum.get(n);
    if(n.kind==='choice')return [next];
    return links.get(n).flatMap(c=>Array(c===next?1:occurs(c)).fill(c));
  }
  return {paths,children};
}
function attributeValue(n,w,s){
  const {type:t,ref}=n.attr;
  if(ref==='r:id')return 'rId1';
  const item=t.startsWith('s:')?s.named.get('simpleType:'+t.slice(2)):w.named.get('simpleType:'+t);
  const first=item?.children[0]?.children.find(e=>e.kind==='enumeration');
  if(first)return first.attr.value;
  const samples={ST_DecimalNumberOrPercent:'1%',ST_LongHexNumber:'00000001',ST_DateTime:'2001-01-01T00:00:00Z',ST_HexColor:'00BBFF',
    's:ST_Panose':'02020603050405020304','s:ST_XmlName':'field','s:ST_Lang':'en-US',
    'xsd:base64Binary':'YQ==','s:ST_OnOff':'true',ST_MacroName:'run','s:ST_String':'example'};
  return samples[t]??'1';
}

function repeated(path){
  return path.findLast((node,i)=>{
    if(node.kind!=='element')return false;
    for(let j=i;j>=1;j--){
      const c=path[j];
      if(c.attr.maxOccurs==='unbounded')return true;
      if(!['choice','group'].includes(path[j-1].kind))return false;
    }
    return false;
  });
}
function specimen(w,s,g,path,repeat){
  const target=path.at(-1),branch=repeat?repeated(path):undefined;
  const key=target.attr.ref??'w:'+target.attr.name;
  const token=' '+key+'="'+attributeValue(target,w,s)+'"';
  const trace=[],inherited=[];
  let position;
  function write(node,index,attrs=[]){
    const main=index!==undefined;
    const next=main?path[index+1]:undefined;
    if(node.kind==='attribute'){
      if(main){
        assert.equal(node,target);
        assert.equal(position,undefined);
        position=true;
        attrs.push('\0');
        return '';
      }
      attrs.push(' '+(node.attr.ref??'w:'+node.attr.name)+'="'+attributeValue(node,w,s)+'"');
      return '';
    }
    if(main&&node.kind==='complexType'&&node.attr.name)inherited.push(node.attr.name);
    const element=node.kind==='element';
    if(main&&element)trace.push('w:'+node.attr.name+(node===branch?'[2]':''));
    let body='',matched=false;
    if(element)attrs=[];
    for(const child of g.children(node,next)){
      if(!matched&&child===next){
        if(child===branch)body+=write(child,undefined,attrs);
        body+=write(child,index+1,attrs);
        matched=true;
      }else body+=write(child,undefined,attrs);
    }
    if(!element)return body;
    const start='<w:'+node.attr.name+(index===0?' xmlns:w="'+w.namespace+'" xmlns:r="'+w.root.attr['xmlns:r']+'"':'');
    return start+attrs.join('')+(body?'>'+body+'</w:'+node.attr.name+'>':'/>');
  }
  const xml=write(path[0],0);
  assert.equal(position,true);
  const bad=xml.replace('\0',''),good=xml.replace('\0',token);
  assert.equal(good.length-bad.length,token.length);
  return {good,bad,xpath:'/'+trace.join('/'),inherited,key};
}

const out=resolve(process.argv[2]),rows=[];
for(const {read,code,family,iso2026} of catalogs(process.argv[3])){
  const w=read('wml.xsd'),s=read('shared-commonSimpleTypes.xsd'),g=graph(w);
  function test(path,variant){
    const attr=path.at(-1),name=path[0].attr.name;
    const {good,bad,xpath,inherited,key}=specimen(w,s,g,path,variant==='repeat');
    const host=inherited.at(-1),line=attr.line;
    const part='word/'+({hdr:'header1',ftr:'footer1',glossaryDocument:'glossary/document',fonts:'fontTable'}[name]??name)+'.xml';
    const id=[code,line,host,variant].join('-');
    const folder=join(out,code);
    mkdirSync(folder,{recursive:true});
    writeFileSync(join(folder,id+'.xml'),good);
    writeFileSync(join(folder,id+'-missing.xml'),bad);
    function validate(xml){
      const r=validateOoxmlSchema(new Map([[part,Buffer.from(xml)]]),[{path:part,contentType:'application/xml'}],family,undefined,{iso2026});
      assert.equal(r.checkedParts,1,id);
      assert.equal(r.skippedParts,0,id);
      return r;
    }
    const baseline=validate(good),failed=validate(bad);
    assert.equal(baseline.issueCount,0,id+' '+good+' '+JSON.stringify(baseline.issues));
    assert.equal(failed.issueCount,1,id+' '+bad+' '+JSON.stringify(failed.issues));
    const issue=failed.issues[0];
    assert.equal(issue.part,part);
    assert.equal(issue.xpath,xpath,id+' '+bad);
    const [prefix,local]=key.split(':');
    assert.ok(issue.detail.includes("The attribute '{"+(prefix==='w'?w.namespace:w.root.attr['xmlns:'+prefix])+'}'+local+"' is required but missing."),issue.detail);
    const groups=path.filter(n=>n.kind==='group'&&n.attr.ref).map(n=>n.attr.ref);
    rows.push({code,line,host,variant,id,attr:key,xpath,inherited,groups,source:sha(good),deleted:sha(bad),issue});
  }
  const required=w.nodes.filter(n=>n.kind==='attribute'&&n.attr.use==='required');
  assert.equal(required.length,124);
  for(const attr of required){
    const path=g.paths.get(attr)?.steps;
    assert.ok(path,code+' '+attr.line);
    test(path,'direct');
    if(repeated(path))test(path,'repeat');
    const owner=path.findLast(n=>n.kind==='complexType');
    for(const n of w.nodes.filter(n=>n.kind==='extension'&&n.attr.base===owner.attr.name&&g.paths.has(n))){
      test([...g.paths.get(n).steps,...path.slice(path.lastIndexOf(owner))],'inherited'+n.line);
    }
  }
  const group=rows.filter(r=>r.code===code),direct=group.filter(r=>r.variant==='direct');
  assert.equal(new Set(direct.map(r=>r.host+'@'+r.attr)).size,124);
  assert.equal(new Set(direct.filter(r=>r.attr==='w:val').map(r=>r.host)).size,59);
  assert.equal(direct.filter(r=>r.attr==='r:id').length,2);
  assert.equal(group.filter(r=>r.variant.startsWith('inherited')).length,code[1]==='T'?21:20);
  assert.ok(group.some(r=>r.variant==='repeat'&&r.groups.length));
  assert.equal(new Set(group.map(r=>r.id)).size,group.length);
}
saveReport(out,'required-hosts',rows);
