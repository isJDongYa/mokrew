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
// SV-12, AT-03. Destructive variants are constructed solely on test ASTs.
// Pair exact diagnostics by part, schema message and XPath, never by counts.
import assert from 'node:assert/strict';
import {test,after} from 'node:test';
import {readFileSync,writeFileSync,mkdirSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {createHash} from 'node:crypto';
const { createBlankDocx } = await installed('growth.document.docx/dist/blank.js');
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { editDocxSubtree } = await installed('growth.document.docx/dist/engine/docxRuntime/ast/xmlPart.js');
const { parseDocxDocumentAst } = await installed('growth.document.docx/dist/engine/docxRuntime/parser/document.js');
const { readDocxXmlPart } = await installed('growth.document.docx/dist/engine/docxRuntime/parser/xmlPart.js');
const { compileDocxArchive } = await installed('growth.document.docx/dist/engine/docxRuntime/compiler/package.js');
const { readOoxmlArchive } = await installed('document/dist/opc/opc/package.js');

const root=join(resolve(process.argv[2]??process.env.MOKREW_TEST1_DIR),'__echoink_document_fixtures__','docx');
const output=resolve(process.argv[3]??'dist/test-results/docx-compile-diagnostics');
const hash=data=>createHash('sha256').update(data).digest('hex');
const bytes=readFileSync(process.argv[4]??new URL('./required-attribute-cases.json',import.meta.url));
const rows=JSON.parse(bytes).removed;
assert.equal(rows.length,103);
const report={tree:buildId(),selectors:hash(bytes),sources:{},variants:[],native:[]};
mkdirSync(output,{recursive:true});
function read(name){
  const data=readFileSync(join(root,name));
  report.sources[name]=hash(data);
  return data;
}
function disk(name,data){
  writeFileSync(join(output,name),data);
  return readFileSync(join(output,name));
}
after(()=>{
  for(const [name,digest] of Object.entries(report.sources))assert.equal(hash(readFileSync(join(root,name))),digest);
  writeFileSync(join(output,'compile-diagnostics.json'),JSON.stringify(report,null,2)+'\n');
});
function locate(part,xpath){
  const indices=[];
  let current=part.tree;
  for(const segment of xpath.slice(1).split('/')){
    const [,name,number]=/^w:([A-Za-z0-9_]+)(?:\[(\d+)\])?$/u.exec(segment);
    let needed=Number(number??1);
    const i=current.children.findIndex(child=>child.kind==='element'&&child.name.localName===name&&
      ['/wordprocessingml/2006/main','/wordprocessingml/main'].some(t=>child.name.namespaceUri.endsWith(t))&&!--needed);
    assert.ok(i>=0,segment+' in '+xpath);
    current=current.children[i];
    indices.push(i);
  }
  return {node:current,indices};
}
function compile(entries,part){
  const projected=parseDocxDocumentAst(entries, 'Variant.docx', { xmlParts: [part] });
  return compileDocxArchive(projected,entries);
}
function specimen(row){
  const entries=readOoxmlArchive(read(row.source));
  const original=readDocxXmlPart(row.path,entries);
  const {node,indices}=locate(original,row.node);
  assert.equal(node.name.localName,row.element);
  const attrs=node.attributes.filter(attr=>attr.name.localName===row.attr);
  assert.equal(attrs.length,1);
  const at=node.attributes.indexOf(attrs[0]);
  const broken=editDocxSubtree(original,indices,draft=>draft.attributes.splice(at,1));
  return {entries,original,node,indices,attr:attrs[0],at,broken,input:compile(entries,broken)};
}
async function issues(s,path){
  const revision=s.state().revision,ast=s.ast(),dirty=s.state().dirty;
  const validated=await s.validateSchema(undefined,path);
  assert.equal(s.state().revision,revision);
  assert.equal(s.ast(),ast);
  assert.equal(s.state().dirty,dirty);
  const list=validated.issues.map(({part,xpath,detail})=>({part,xpath,detail}));
  assert.equal(list.length,validated.issueCount);
  assert.ok(validated.checkedParts>0);
  return list;
}
async function checkOutput(name,data,path){
  const b=disk(name,data),s=open(name,b);
  try{
    const issuesAtOutput=await issues(s,path);
    return {sha:hash(b),partSha:hash(readOoxmlArchive(b).get(path)),issues:issuesAtOutput};
  }finally{s.close()}
}
function target(list,row){
  const matches=list.filter(i=>i.part===row.path&&i.detail.includes('}'+row.element+"'")&&
    i.detail.includes('}'+row.attr+"'")&&i.detail.includes('required but missing'));
  assert.equal(matches.length,1,row.name+' missing specified diagnosis');
  assert.ok(matches[0].xpath);
  return matches[0];
}
function apply(s,command){
  const old=s.ast(),before=s.state().revision;
  const change=s.apply(command),edited=s.ast();
  assert.ok(change.changed);
  assert.notEqual(edited,old);
  assert.ok(s.undo()&&s.ast()===old);
  assert.ok(s.redo()&&s.ast()===edited);
  return {command,before,after:s.state().revision,changed:change.changedParts};
}
const file=(row,action)=>row.name.slice(0,-5)+'-'+action+'.docx';
async function matrix(row){
  const {entries,node,attr,at,input}=specimen(row);
  const malformed=readOoxmlArchive(input);
  const part=readDocxXmlPart(row.path,malformed);
  const host=locate(part,row.node);
  const parent=host.indices.slice(0,-1),slot=host.indices.at(-1);
  const original=read(row.source),s=open(row.source,original);
  try{assert.deepEqual(await issues(s,row.path),[])}finally{s.close()}
  const record={name:row.name,path:row.path,node:row.node,source:row.source,sourcePart:hash(entries.get(row.path)),attr:attr.name.qualifiedName};
  record.missing=await checkOutput(file(row,'missing'),input,row.path);
  const expected=target(record.missing.issues,row);
  assert.equal(expected.xpath,row.node);
  assert.deepEqual(record.missing.issues,[expected]);
  const restored=editDocxSubtree(part,host.indices,d=>d.attributes.splice(at,0,structuredClone(attr)));
  assert.deepEqual(locate(restored,row.node).node,node);
  const removed=editDocxSubtree(part,parent,d=>d.children.splice(slot,1));
  const replace=(source,marker)=>editDocxSubtree(removed,parent,d=>{
    const next=structuredClone(source);
    d.children.splice(slot,0,{kind:'comment',value:marker},next);
  });
  const valid=replace(node,'replacement host'),invalid=replace(host.node,'new host without attribute');
  assert.notEqual(locate(valid,row.node).node,node);
  assert.deepEqual(locate(valid,row.node).node,node);
  assert.notEqual(locate(invalid,row.node).node,host.node);
  assert.deepEqual(locate(invalid,row.node).node,host.node);
  for(const [action,xml] of Object.entries({restore:restored,remove:removed,replace:valid,recreateMissing:invalid})){
    const out=await checkOutput(file(row,action),compile(malformed,xml),row.path);
    record[action]=out;
    assert.notEqual(out.partSha,record.missing.partSha);
    if(action==='remove'){
      assert.ok(!out.issues.some(i=>i.detail===expected.detail),'missing attribute persisted after host removed');
      out.otherProblems=out.issues.length;
      // Required child removals create a different, independently located error.
      const next={'Q066.docx':'hps','Q077.docx':'dataType','Q078.docx':'dataSource'}[row.name];
      const required=['Q067.docx','Q070.docx','Q071.docx','Q072.docx','Q083.docx','Q085.docx'].includes(row.name);
      if(next||required){
        assert.equal(out.otherProblems,1);
        const parentPath=row.node.slice(0,row.node.lastIndexOf('/'));
        assert.equal(out.issues[0].xpath,parentPath+(next?'/w:'+next:''));
        assert.match(out.issues[0].detail,next?/not expected/u:/Missing child/u);
      }else assert.deepEqual(out.issues,[]);
    }else if(action==='recreateMissing')assert.deepEqual(out.issues,[expected]);
    else assert.deepEqual(out.issues,[]);
  }
  const active=open(row.name,input);
  try{
    const command={kind:'word.insertParagraph',text:'SV12 unrelated edit.'};
    const baseline=await issues(active);
    assert.deepEqual(target(baseline,row),expected);
    record.baseline=baseline;
    if(['Q080.docx','Q081.docx'].includes(row.name)){
      const old=active.ast();
      assert.throws(()=>active.apply(command),/protect|保护/iu);
      assert.equal(active.ast(),old);
      assert.deepEqual(await issues(active),baseline);
      record.refused=true;
    }else{
      record.local=apply(active,command);
      const draft=active.ast();
      assert.deepEqual(await issues(active),baseline);
      for(const mode of ['incremental','full']){
        const bytes=compileDocxArchive(draft,readOoxmlArchive(input),mode);
        const name=file(row,mode);
        const cold=open(name,disk(name,bytes));
        try{
          assert.equal(cold.ast().word.blocks.at(-1).text,command.text);
          assert.deepEqual(await issues(cold),baseline);
          record[mode]={sha:hash(bytes),partSha:hash(readOoxmlArchive(bytes).get(row.path)),sameDiagnostics:true};
        }finally{cold.close()}
      }
    }
  }finally{active.close()}
  return record;
}
test('SV-12 / AT-03 Q001–Q103 host variants and complete diagnosis pairs',async()=>{
  const failures=[];
  for(const row of rows){
    try{report.variants.push(await matrix(row))}
    catch(error){
      failures.push(row.name);
      console.error(row.name,error.stack.slice(0,650));
    }
  }
  assert.deepEqual(failures,[]);
  assert.equal(report.variants.filter(r=>r.local).length,101);
});

test('SV-12 active paragraph styling, original value, removal and distinct replacement',async()=>{
  const row=rows[0],{input,attr}=specimen(row);
  assert.equal(row.name,'Q001.docx');
  assert.equal(attr.value,'Heading1');
  const actions={
    unrelatedProperty:{alignment:'right'},originalValue:{styleId:attr.value},
    removeStyle:{styleId:null},otherValue:{styleId:'Header'},
  };
  for(const [action,paragraphFormat] of Object.entries(actions)){
    const name=file(row,action);
    const s=open(name,input);
    try{
      const baseline=await issues(s),known=target(baseline,row);
      const expected=action==='unrelatedProperty'?baseline:baseline.filter(i=>i!==known);
      const command={kind:'word.setParagraphFormat',paragraphId:s.ast().word.blocks[0].id,paragraphFormat};
      const local=apply(s,command);
      assert.deepEqual(await issues(s),expected);
      const saved=disk(name,s.save());
      const cold=open(name,saved);
      try{
        const final=await issues(cold);
        assert.deepEqual(final,expected);
        const prop=locate(cold.ast().mainPart,row.node.slice(0,row.node.lastIndexOf('/'))).node;
        const child=prop.children.find(n=>n.name?.localName==='pStyle');
        if(action==='removeStyle')assert.equal(child,undefined);
        else if(action==='unrelatedProperty'){
          assert.ok(child&&!child.attributes.some(a=>a.name.localName===row.attr));
          assert.equal(cold.ast().word.blocks[0].paragraphFormat.alignment,'right');
        }else{
          assert.equal(child.attributes.find(a=>a.name.localName===row.attr).value,paragraphFormat.styleId);
          assert.equal(cold.ast().word.blocks[0].styleId,paragraphFormat.styleId);
        }
        report.native.push({action,input:hash(input),output:hash(saved),...local,baseline,final,targetResolved:!final.some(i=>i.part===known.part&&i.detail===known.detail)});
      }finally{cold.close()}
    }finally{s.close()}
  }
});

test('SV-12 blank Word package, fresh image relationship and same-count relocated problem',async()=>{
  const row=rows[0],blank=Buffer.from(createBlankDocx()),s=open('Blank.docx',blank);
  const picture='docx-72-berth-route.png',png=read(picture);
  let first;
  try{
    assert.deepEqual(await issues(s),[]);
    const add=apply(s,{kind:'word.insertParagraph',text:'Second paragraph.'});
    first=disk('blank-second.docx',s.save());
    const image=apply(s,{kind:'word.insertImage',paragraphId:s.ast().word.blocks[0].id,offset:0,width:32,height:32,
      fileName:'added.png',base64:png.toString('base64'),mimeType:'image/png'});
    delete image.command.base64;
    image.asset=picture;
    assert.deepEqual(await issues(s),[]);
    const saved=disk('blank-image.docx',s.save());
    const cold=open('blank-image.docx',saved);
    try{
      const dest='word/media/added.png',rels='word/_rels/document.xml.rels';
      assert.deepEqual(await issues(cold),[]);
      const link=cold.ast().container.relationshipSets.find(x=>x.sourcePart===row.path);
      assert.equal(link.relationshipPart,rels);
      assert.equal(link.relationships.length,1);
      assert.equal(link.relationships[0].resolvedTarget,dest);
      assert.equal(link.relationships[0].targetMode,'Internal');
      assert.equal(cold.ast().word.blocks[0].runs[0].image.resourceId,dest);
      const parts=readOoxmlArchive(saved);
      assert.equal(hash(parts.get(dest)),hash(png));
      const changed=['[Content_Types].xml',rels,row.path,dest].sort();
      assert.deepEqual([...image.changed].sort(),changed);
      const original=readOoxmlArchive(first);
      const partHashes=changed.map(path=>({path,prior:original.has(path)?hash(original.get(path)):null,final:hash(parts.get(path))}));
      assert.ok(partHashes.every(p=>p.prior!==p.final));
      report.native.push({action:'blankImage',input:hash(blank),add,first:hash(first),image,output:hash(saved),partHashes,link,final:[]});
    }finally{cold.close()}
  }finally{s.close()}

  const {broken}=specimen(row);
  const entries=readOoxmlArchive(first),main=readDocxXmlPart(row.path,entries);
  const originalParent=locate(broken,row.node.slice(0,row.node.lastIndexOf('/'))).node;
  const wrong=locate(broken,row.node).node;
  for(const pos of [1,2]){
    const cursor=locate(main,'/w:document/w:body/w:p['+pos+']');
    const changed=editDocxSubtree(main,cursor.indices,draft=>{
      assert.ok(!draft.children.some(n=>n.name?.localName==='pPr'));
      draft.children.unshift({kind:'element',name:structuredClone(originalParent.name),attributes:[],children:[structuredClone(wrong)]});
    });
    const name='blank-fault-'+pos+'.docx';
    const result=await checkOutput(name,compile(entries,changed),row.path);
    assert.equal(result.issues.length,1);
    const item=target(result.issues,row);
    assert.equal(item.xpath,row.node.replace('[1]','['+pos+']'));
    if(pos===2){
      const prior=report.native.at(-1).issues[0];
      assert.equal(item.detail,prior.detail);
      assert.notEqual(item.xpath,prior.xpath);
    }
    report.native.push({action:'blankFault'+pos,input:hash(first),...result});
  }
});
