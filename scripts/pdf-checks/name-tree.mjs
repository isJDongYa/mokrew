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
import { compile, engine, out, parse, read, sample, save, sha, verifier } from './support/runtime.mjs';
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { writeFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { execFileSync } from 'node:child_process';
const {applyPdfDocumentAstMutation:apply}=await engine('document/pdfDocumentAst');
const {collectPdfNameTree}=await engine('document/pdfDocumentStructureHelpers');
const {createPdf2DocumentSession:open}=await engine('editing/pdfDocumentSession');
const {extractPdfNamedDestinations:names}=await engine('document/pdfDestinationStructure');
const { decodePdfTextString:decode } = await installed('document/dist/pdf/syntax/pdfTextString.js');
const file='pdf-35-canal-survey-page-tree.pdf',source=sample(file);
const hex=value=>Buffer.from(value,'latin1').toString('hex');
const treeOf=(ast,key='Dests')=>collectPdfNameTree(ast.model,ast.model.resolve(ast.model.catalog.entries.Names).entries[key]);
const write=(file,data)=>{const path=join(out,file);writeFileSync(path,data);return readFileSync(path)};

function fixture(ordered=false) {
  const ast=parse(source);
  const ref=i=>({kind:'ref',objectNumber:ast.model.trailer.entries.Size+i,generationNumber:0});
  const dict=entries=>({kind:'dict',entries}),obj=(i,entries)=>({ref:ref(i),value:dict(entries)});
  const dest=i=>[ast.pages[i].pageRef,{kind:'name',value:'Fit'}];
  const leaf=(i,k1,v1,k2,v2)=>obj(i,{Names:[k1,dest(v1),k2,dest(v2)],Limits:[k1,k2],LeafTag:'Keep-'+i});
  // The displayed order of C, D, Z differs from the order of the original bytes.
  const c=ordered ? '\xef\xbb\xbfz' : '\xef\xbb\xbfC',d=ordered ? '\xfe\xff\x00\xfd' : '\xfe\xff\x00D';
  return compile(apply(ast,{objects:[
    {ref:ast.model.trailer.entries.Root,value:dict({...ast.model.catalog.entries,
      Names:dict({Dests:ref(0)}),OpenAction:'A',OldLeaf:ref(1)})},
    obj(0,{Kids:[ref(3),ref(4)]}),leaf(1,'A',0,'Z',1),leaf(2,c,1,d,2),
    obj(3,{Kids:[ref(1)],Limits:['A','Z']}),obj(4,{Kids:[ref(2)],Limits:[c,d]})
  ]}));
}

function cycle(session,edit) {
  const previous=session.ast();
  const result=session.apply(edit),next=session.ast();
  assert.equal(result.changed,true);
  session.undo();
  assert.equal(session.ast(),previous);
  session.redo();
  assert.equal(session.ast(),next);
  return next;
}
function inspect(ast,expected) {
  const model=ast.model,tree=treeOf(ast);
  assert.deepEqual(tree.entries.map(e=>hex(e.name)),expected);
  assert.equal(tree.nodes.length,5);
  assert.equal(tree.nodes[0].limits,undefined);
  const branch=model.resolve(model.resolve(model.catalog.entries.Names).entries.Dests);
  assert.equal(branch.entries.Names,undefined);
  for (const [i,kid] of branch.entries.Kids.entries()) {
    const parent=model.resolve(kid),child=model.resolve(parent.entries.Kids[0]);
    assert.deepEqual(parent.entries.Limits.map(hex),expected.slice(i*2,i*2+2));
    assert.deepEqual(child.entries.Limits.map(hex),expected.slice(i*2,i*2+2));
    assert.equal(child.entries.LeafTag,'Keep-'+(i+1));
  }
  const old=model.resolve(model.catalog.entries.OldLeaf);
  assert.equal(old.entries.Names[0],'A');
  assert.deepEqual(old.entries.Limits,['A','Z']);
  return {entries:tree.entries.map(e=>({name:decode(e.name),hex:hex(e.name),leaf:e.sourceNodeRef})),
    nodes:tree.nodes.map(e=>({...e,limits:e.limits?.map(hex)})),openAction:hex(model.catalog.entries.OpenAction)};
}
for (const ordered of [true,false]) test('PDF-S01-016 nested leaf boundaries, '+(ordered?'matching':'divergent')+' byte and display order',()=>{
  const prefix=ordered?'names-control':'names';
  const input=write(prefix+'-before.pdf',fixture(ordered)),session=open('names.pdf',input);
  const preserved=ordered ? ['efbbbf7a','feff00fd'] : ['efbbbf43','feff0044'];
  const before=inspect(session.ast(),['41','5a',...preserved]);
  const next=cycle(session,{operation:'updateNamedDestination',destinationName:'A',name:'铜'});
  const expected=['5a',...preserved,'feff94dc'];
  const checked=ast=>{
    const view=inspect(ast,expected);
    assert.equal(view.openAction,'feff94dc');
    assert.deepEqual(Object.fromEntries(names(ast.model).map(row=>[row.name,row.pageNumber])),
      ordered?{Z:2,z:2,ý:3,铜:1}:{Z:2,C:2,D:3,铜:1});
    return view;
  };
  const edited=checked(next);
  const bytes=write(prefix+'-after.pdf',compile(next));
  assert.deepEqual(bytes.subarray(0,input.length),input);
  session.close();
  const reopened=checked(parse(bytes));
  assert.deepEqual(reopened,edited);
  // Some external validators normalize mixed string encodings before
  // comparing. Read raw bytes before running any repair-capable validator.
  const check=which=>JSON.parse(execFileSync(verifier,['-c',[
    'import json,sys,pikepdf',
    'with pikepdf.open(sys.argv[1],attempt_recovery=False) as document:',
    ' keys=[]',
    ' for branch in document.Root.Names.Dests.Kids:',
    '  node=branch.Kids[0]',
    '  pair=[bytes(node.Names[i]).hex() for i in [0,2]]',
    '  assert pair==[bytes(x).hex() for x in branch.Limits]==[bytes(x).hex() for x in node.Limits]',
    '  keys.extend(pair)',
    ' assert keys==sorted(keys) and bytes(document.Root.OpenAction).hex()==keys[int(sys.argv[2])]',
    ' assert not document.get_warnings()',
    ' print(json.dumps(dict(keys=keys,diagnostics=document.check_pdf_syntax())))'
  ].join('\n'),join(out,prefix+'-'+which+'.pdf'),which==='before'?'0':'-1'],{encoding:'utf8'}));
  const external={before:check('before'),after:check('after')};
  assert.deepEqual(external.before.keys,['41','5a',...preserved]);
  assert.deepEqual(external.after.keys,expected);
  if (ordered) assert.deepEqual(external.before.diagnostics,[]);
  assert.equal(external.before.diagnostics.length,external.after.diagnostics.length);
  for (const message of [...external.before.diagnostics,...external.after.diagnostics])
    assert.match(message,/keys are not sorted in validate/u);
  save(prefix+'-tree',{source:sha(source),input:sha(input),output:sha(bytes),before,edited,reopened,external});
});

test('PDF non-ASCII attachment names and descriptions match in the live AST and read-back',()=>{
  const session=open(file,source),attachment=ast=>read(ast,{scope:'attachments'}).items[0];
  const added=cycle(session,{operation:'addAttachment',filename:'术语.txt',description:'描述',contentType:'text/plain',dataBase64:'QUJD'});
  const initial=attachment(added);
  assert.equal(initial.filename,'术语.txt');
  assert.equal(initial.description,'描述');
  const next=cycle(session,{operation:'updateAttachment',attachmentId:initial.id,filename:'目录.txt',description:'修订'});
  const result=attachment(next);
  assert.equal(result.filename,'目录.txt');
  assert.equal(result.description,'修订');
  assert.equal(decode(treeOf(next,'EmbeddedFiles').entries[0].name),'目录.txt');
  const bytes=write('name-attachment.pdf',compile(next));
  session.close();
  const final=attachment(parse(bytes));
  assert.deepEqual(final,result);
  save('attachment',{initial,result,final,output:sha(bytes)});
});
