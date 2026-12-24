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
// AU-01: per-script output audit. Record fixture hashes, commands, targets and diagnostics,
// but never persist document bytes or inline command payloads.
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { readDocxXmlPart } = await installed('growth.document.docx/dist/engine/docxRuntime/parser/xmlPart.js');
const { readOoxmlArchive } = await installed('document/dist/opc/opc/package.js');

const digest=value=>createHash('sha256').update(value).digest('hex');
const fingerprint=value=>digest(JSON.stringify(value));
function canonical(node){
  if(!node.name)return [node.kind,node.value];
  return [node.name.namespaceUri,node.name.localName,
    node.attributes.map(a=>[a.name.namespaceUri,a.name.localName,a.value]).sort(),
    node.children.map(canonical)];
}
function locate(tree,xpath){
  // The selected tests use literal qualified element paths from the
  // validator. Refuse unsupported selectors instead of guessing a host.
  let node=tree;
  for(const step of xpath.split('/').slice(1)){
    const match=/^([\w.-]+(?::[\w.-]+)?)(?:\[(\d+)\])?$/u.exec(step);
    assert.ok(match,'unsupported diagnostic path '+xpath);
    const candidates=node.children.filter(child=>child.kind==='element'&&child.name.qualifiedName===match[1]);
    assert.ok(match[2]||candidates.length===1,'ambiguous diagnostic path '+xpath);
    node=candidates[Number(match[2]??1)-1];assert.ok(node,'missing diagnostic host '+xpath);
  }
  return node;
}
function inspectNode(entries,part,xpath){
  const tree=readDocxXmlPart(part,entries).tree;
  const host=locate(tree,xpath);
  return {qname:host.name.qualifiedName,digest:fingerprint(canonical(host))};
}
async function inspect(bytes){
  const s=open('Audit.docx',bytes);
  try{
    const ast=s.ast(),before=s.state();
    assert.equal(before.sourceHash,digest(bytes));
    const validation=await s.validateSchema(),entries=readOoxmlArchive(bytes);
    assert.equal(validation.issueCount,validation.issues.length);
    assert.ok(validation.checkedParts>0);
    const issues=validation.issues.map(({part,xpath,detail})=>{
      assert.ok(xpath&&detail);
      return {part,xpath,detail,host:inspectNode(entries,part,xpath)};
    });
    const members=Object.fromEntries([...entries.keys()].map(path=>[path,digest(entries.get(path))]));
    const relationships={};
    for(const set of ast.container.relationshipSets){
      relationships[set.relationshipPart]=Object.fromEntries(set.relationships.map(r=>[r.id,fingerprint([r.type,r.targetMode,r.target,r.resolvedTarget])]));
    }
    assert.strictEqual(s.ast(),ast);assert.deepEqual(s.state(),before);
    return {family:validation.family,checked:validation.checkedParts,skipped:validation.skippedParts,issues,members,relationships};
  }finally{s.close()}
}
function deltas(before,after){
  const inherited=[],removed=[...before.issues],added=[];
  for(const issue of after.issues){
    const i=removed.findIndex(original=>original.part===issue.part&&original.xpath===issue.xpath&&original.detail===issue.detail
      &&original.host.digest===issue.host.digest);
    if(i>=0)inherited.push(removed.splice(i,1)[0]);
    else added.push(issue);
  }
  const files=new Set([...Object.keys(before.members),...Object.keys(after.members)]);
  const paths=new Set([...before.issues,...after.issues].map(i=>i.part));
  const parts=[];
  for(const path of [...files].sort()){
    const prior=before.members[path],final=after.members[path];
    if(prior===final&&!paths.has(path))continue;
    const status=!prior?'created':!final?'removed':prior===final?'retained':'rewritten';
    const row={path,status,prior,final};
    if(path.endsWith('.rels')){
      const a=before.relationships[path]??{},b=after.relationships[path]??{};
      row.links=[...new Set([...Object.keys(a),...Object.keys(b)])].filter(id=>a[id]!==b[id])
        .map(id=>({id,prior:a[id],final:b[id]}));
    }
    parts.push(row);
  }
  return {parts,inherited,removed,added};
}

export function outputAudit(){
  const states=new WeakMap(),queue=[];
  return {
    command(session,command,before,receipt){
      const after=session.state();
      const commands=states.get(session)??[];
      assert.equal(before.revision,commands.at(-1)?.after??0);
      assert.equal(before.revision,receipt.baseRevision);
      assert.equal(after.revision,receipt.revision+2);
      assert.equal(after.cursor,before.cursor+1);
      const targets=Object.fromEntries(Object.entries(command).filter(([key])=>key.endsWith('Id')));
      commands.push({kind:command.kind,targets,commandDigest:fingerprint(command),before:before.revision,
        applied:receipt.revision,after:after.revision,changed:receipt.changedParts});
      states.set(session,commands);
    },
    save(session,input,output,name,prior){
      const commands=states.get(session);
      assert.ok(commands?.length,'No preceding command for '+name);
      assert.equal(digest(input),prior.sourceHash,'Wrong source for '+name);
      assert.equal(commands.at(-1).after,prior.revision,'Wrong output revision for '+name);
      assert.equal(session.state().revision,prior.revision);
      assert.equal(session.state().dirty,false);
      queue.push({name,commands,input,output});
      states.delete(session);
    },
    async report(){
      const cache=new Map(),records=[];
      async function snapshot(bytes){
        const id=digest(bytes);
        if(!cache.has(id))cache.set(id,await inspect(bytes));
        return cache.get(id);
      }
      const parents=new Map();
      for(const {name,input,output,commands} of queue){
        const source=digest(input),saved=digest(output);
        const a=await snapshot(input),b=await snapshot(output);
        const delta=deltas(a,b);
        assert.equal(a.family,b.family);
        records.push({name,source,parent:parents.get(source),saved,commands,family:a.family,
          checked:[a.checked,b.checked],skipped:[a.skipped,b.skipped],...delta});
        parents.set(saved,name);
      }
      return records;
    },
  };
}

// Controlled counterexamples test the matcher, not a product edit.
export async function diagnosticDifference(source,output){
  const before=await inspect(source),after=await inspect(output);
  return {source:digest(source),saved:digest(output),...deltas(before,after)};
}
