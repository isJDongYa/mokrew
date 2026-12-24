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
// MC-08. Replay the 103 missing-attribute specimens against the current engine.
// The independent input list supplies only selectors and fixture names.
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync,mkdirSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {createHash} from 'node:crypto';
import {unzipSync,zipSync,strToU8,strFromU8} from 'fflate';
import {SaxesParser} from 'saxes';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');

const source=join(resolve(process.argv[2]??process.env.MOKREW_TEST1_DIR),'__echoink_document_fixtures__','docx');
const output=resolve(process.argv[3]??'dist/test-results/docx-schema-retention');
const selectors=readFileSync(process.argv[4]??new URL('./required-attribute-cases.json',import.meta.url));
const scenarios=JSON.parse(selectors).removed;
const hash=data=>createHash('sha256').update(data).digest('hex');
const report={tree:buildId(),selectors:hash(selectors),sources:{},results:[]};
assert.equal(scenarios.length,103);
mkdirSync(output,{recursive:true});

function remove(parts,{path,node,attr}){
  const xml=strFromU8(parts[path]),tags=node.slice(1).split('/').map(key=>{
    const [,name,number]=/^w:([A-Za-z0-9_]+)(?:\[(\d+)\])?$/u.exec(key);
    return {name,number:Number(number??1)};
  });
  const parser=new SaxesParser({xmlns:true});
  const branch=[{matched:true,counts:new Map()}];
  let hit;
  parser.on('opentag',element=>{
    const parent=branch.at(-1),requested=tags[branch.length-1];
    const ordinal=(parent.counts.get(element.uri+'/'+element.local)??0)+1;
    parent.counts.set(element.uri+'/'+element.local,ordinal);
    const matched=parent.matched&&element.local===requested?.name&&ordinal===requested.number;
    branch.push({matched,counts:new Map()});
    if(matched&&branch.length===tags.length+1){
      const attrs=Object.values(element.attributes).filter(a=>a.local===attr);
      assert.equal(attrs.length,1,node+' @'+attr);
      const end=parser.position,start=xml.lastIndexOf('<',end-1);
      const tag=xml.slice(start,end);
      const shorter=tag.replace(new RegExp('\\s+'+attrs[0].name+'\\s*=\\s*(?:"[^"]*"|\'[^\']*\')','u'),'');
      assert.notEqual(tag,shorter);
      assert.equal(hit,undefined);
      hit=xml.slice(0,start)+shorter+xml.slice(end);
    }
  });
  parser.on('closetag',()=>branch.pop());
  parser.write(xml).close();
  assert.ok(hit,node);
  parts[path]=strToU8(hit);
}
async function issue(s,row,baseline){
  const v=await s.validateSchema(undefined,row.path);
  const issues=v.issues.map(i=>({xpath:i.xpath,detail:i.detail}));
  if(baseline)assert.deepEqual(issues,baseline,'New or relocated schema errors after word.insertParagraph at '+row.path);
  const item=v.issues.find(i=>i.part===row.path&&i.detail.includes('}'+row.element+"'")&&
    i.detail.includes('}'+row.attr+"'")&&i.detail.includes('required but missing'));
  return item&&{xpath:item.xpath,detail:item.detail,issues};
}
function apply(s,command){
  const old=s.ast(),before=s.serialize();
  const receipt=s.apply(command),after=s.ast();
  assert.equal(receipt.changed,true);
  assert.ok(s.undo()&&s.ast()===old);
  assert.ok(Buffer.from(s.serialize()).equals(before));
  assert.ok(s.redo()&&s.ast()===after);
  return receipt.changedParts;
}
const failures=[];
for(const row of scenarios){
  let s;
  try{
    const bytes=readFileSync(join(source,row.source));
    report.sources[row.source]=hash(bytes);
    const parts=unzipSync(bytes);
    remove(parts,row);
    const original=Buffer.from(zipSync(parts,{mtime:new Date(2001,0,1)}));
    s=open(row.name,original);
    const initial=await issue(s,row);
    assert.ok(initial,row.name+' missing initial error: '+row.attr);
    assert.equal(hash(s.save()),hash(original));
    const {issues,...targetIssue}=initial;
    const result={name:row.name,source:row.source,part:row.path,input:hash(original),initial:targetIssue,baselineCount:issues.length};
    const command={kind:'word.insertParagraph',text:'Separate local review'};
    if(['Q080.docx','Q081.docx'].includes(row.name)){
      const old=s.ast();
      assert.throws(()=>s.apply(command),error=>{
        assert.match(error.message,/protect|保护/iu);
        result.refused=error.message;
        return true;
      });
      assert.equal(s.ast(),old);assert.equal(hash(s.serialize()),hash(original));
    }else{
      result.command=command.kind;
      result.changedParts=apply(s,command);
      const saved=s.save();
      s.close();
      writeFileSync(join(output,row.name),saved);
      s=open(row.name,readFileSync(join(output,row.name)));
      result.output=hash(saved);
      const after=await issue(s,row,issues);
      assert.deepEqual(after,initial);
      result.after={xpath:after.xpath,detail:after.detail,additionalIssues:0};
      assert.equal(s.ast().word.blocks.at(-1).text,command.text);
    }
    const target=s.ast().word.documentFamily==='strict'?'transitional':'strict';
    const conversion=await s.convertConformance(target,()=>assert.fail('must not publish invalid conversion'));
    assert.equal(conversion.ready,false);
    assert.ok(conversion.issues.some(i=>i.part===row.path&&i.reason==='source-schema'));
    result.conversion={target,ready:conversion.ready,issues:conversion.issueCount};
    if(row.name==='Q001.docx'){
      const fix={kind:'word.setParagraphFormat',paragraphId:s.ast().word.blocks[0].id,paragraphFormat:{styleId:'Header'}};
      result.repair={command:fix,changedParts:apply(s,fix)};
      const repaired=s.save();
      s.close();
      s=open('fixed.docx',repaired);
      assert.equal(await issue(s,row),undefined);
      assert.equal(s.ast().word.blocks[0].styleId,'Header');
      result.repair.output=hash(repaired);
      result.repair.targetResolved=true;
    }
    report.results.push(result);
  }catch(error){
    failures.push([row.name,error.message]);
    console.error(row.name,error.message.slice(0,280));
  }finally{s?.close()}
}
for(const [name,digest] of Object.entries(report.sources))assert.equal(hash(readFileSync(join(source,name))),digest);
assert.equal(buildId(),report.tree);
writeFileSync(join(output,'attribute-retention.json'),JSON.stringify(report,null,2)+'\n');
console.log('Retained',report.results.length,'of',scenarios.length);
assert.equal(failures.length,0);
