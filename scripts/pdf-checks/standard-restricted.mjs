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
import {after} from 'node:test';
import {verify} from './support/standard-verify.mjs';
import {installed} from '../document-check.mjs';
import {witness} from './support/standard-sources.mjs';
import {test} from 'node:test';
import assert from 'node:assert/strict';
import {existsSync, readFileSync, writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {engine, parse, compile, read, out, sha} from './support/runtime.mjs';

const {applyPdfDocumentAstMutation:apply}=await engine('document/pdfDocumentAst');
const {createPdfIncrementalUpdate:malformedInput}=await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const {pdfSignatureRules}=await engine('document/pdfSignatureDeclarations');
const {createPdfAnnotationSnapshot:annotation}=await engine('document/pdfAnnotationStructure');
const {countPdfSignatures}=await engine('editing/pdfSignatureEditingPolicy');
const {createPdf2DocumentSession:open}=await engine('editing/pdfDocumentSession');
const ref=objectNumber=>({kind:'ref',objectNumber,generationNumber:0});
const dict=entries=>({kind:'dict',entries}),name=value=>({kind:'name',value});
const options={strictSyntax:true,strictPageTree:true,repairPageTree:false};
const strict={...options,strictFields:true};
const record=(key,data)=>{
  const hash=sha(data);
  const path=join(out,hash+'-'+key+'.pdf');
  if (!existsSync(path)) writeFileSync(path,data);
  const bytes=readFileSync(path);
  assert.equal(sha(bytes),hash);
  return {hash,bytes};
};
const e=v=>v.kind==='stream'?v.dict.entries:v.entries;
function change(node,keys,value) {
  const properties={...e(node)};
  const [k,...rest]=keys;
  if (!rest.length) properties[k]=value;
  else properties[k]=change(properties[k],rest,value);
  return node.kind==='stream'?{...node,dict:dict(properties)}:dict(properties);
}

function inspect(ast,target,role) {
  if (role.startsWith('Field')) {
    const item=read(ast,{scope:'fields',limit:100}).items.find(f=>f.ref===target.objectNumber+':0');
    assert.ok(item);
    for(const k of ['richTextValue','defaultStyle','quadding']) assert.ok(!Object.hasOwn(item,k));
    return {type:item.type,name:item.name,value:item.value,flags:item.flags};
  }
  if (role.startsWith('Annot')) {
    const {dictionaryKeys,...item}=annotation(ast.model,target,{});
    if (role==='AnnotPopup') assert.ok(!item.appearance && !item.appearanceState);
    if (role==='AnnotLink') assert.ok(!item.path);
    if (role==='AnnotPolygon') assert.ok(!item.lineEndings);
    if (role==='AnnotPolyLine') assert.ok(!item.borderEffect);
    return {subtype:item.subtype,rect:item.rect,id:item.id,contents:item.contents,
      lineEndings:item.lineEndings,borderEffect:item.borderEffect,vertices:item.vertices};
  }
  if (role==='DocTimeStamp') {
    const rules=pdfSignatureRules(ast.model,target.objectNumber+' 0',ast.model.resolve(target),true);
    assert.deepEqual(rules,{kind:'timestamp',fieldLocks:[]});
    return rules;
  }
  return {pages:ast.pages.length};
}

const original=f=>parse(witness(f),strict);
const type1=original('F112').model.resolve(ref(5));
const unicode=original('F057').model.resolve(ref(14));
function exercise(file,schema,n,changes,prefix=[]) {
  for (const [key,chosen] of Object.entries(changes)) test(schema+' /'+key,()=>{
    const source=record('base',witness(file));
    const tree=parse(source.bytes,strict);
    const pointer=ref(n),label=n+' 0',path=[...prefix,key];
    const saved=tree.objectNodes.get(label);
    assert.ok(saved?.source);
    const before=inspect(tree,pointer,schema);
    const lookup=tree=>path.reduce((v,k)=>e(v)[k],tree.model.resolve(pointer));
    assert.equal(lookup(tree),undefined);
    const extra=[];
    let value=chosen;
    if (chosen.kind==='stream') {
      value=ref(tree.model.trailer.entries.Size);
      assert.ok(!tree.model.objects.has(value.objectNumber+' 0'));
      extra.push({ref:value,value:chosen});
    }
    const objects=[{ref:pointer,value:change(saved.value,path,value)},...extra];
    // Only the input fixture generator is allowed to bypass the editor.
    const raw=record('input',malformedInput(tree.model,{objects}));
    const imported=parse(raw.bytes,options);
    const warning=imported.diagnostics.find(d=>d.code.startsWith('pdf-field.') &&
      d.detail.owner.objectNumber===n && JSON.stringify(d.detail.path)===JSON.stringify(path));
    assert.ok(warning,JSON.stringify(imported.diagnostics.slice(0,3)));
    const {code,detail}=warning;
    assert.ok(['pdf-field.invalid-context','pdf-field.preserve-only'].includes(code));
    assert.deepEqual(imported.source.crossReferenceRepairs,[]);
    assert.deepEqual(imported.pageTreeRepairs,[]);
    assert.deepEqual(lookup(imported),value);
    assert.deepEqual(inspect(imported,pointer,schema),before);
    const rejected=error=>error.code===code && JSON.stringify(error.detail)===JSON.stringify(detail);
    assert.throws(()=>parse(raw.bytes,strict),rejected);
    assert.throws(()=>apply(tree,{objects}),rejected);
    assert.equal(lookup(tree),undefined);
    assert.equal(tree.revision,0);
    const untouched=record('untouched',compile(imported));
    assert.deepEqual(untouched.bytes,raw.bytes);
    assert.deepEqual(lookup(parse(untouched.bytes,options)),value);
    let savedCopy;
    if (countPdfSignatures(tree.model)) {
      assert.throws(()=>open(file+'.pdf',raw.bytes),{code:'PDF_SIGNED_EDITING_BLOCKED'});
      assert.throws(()=>compile(imported,{mode:'full'}),{code:'signature'});
      savedCopy={protected:true};
    } else {
      // Leave the legacy object in the original prefix, publish a legal
      // sibling edit, then repair only the offending field in its own revision.
      const root=tree.model.trailer.entries.Root;
      const catalog=tree.model.resolve(root);
      const next=apply(imported,{objects:[{ref:root,value:change(catalog,['XXFieldProbe'],true)}]});
      const kept=record('retained',compile(next));
      assert.deepEqual(kept.bytes.subarray(0,raw.bytes.length),raw.bytes);
      const reopened=parse(kept.bytes,options);
      assert.equal(reopened.model.catalog.entries.XXFieldProbe,true);
      assert.deepEqual(lookup(reopened),value);
      assert.deepEqual(inspect(reopened,pointer,schema),before);
      const repair=apply(reopened,{objects:[{ref:pointer,value:saved.value}]});
      const fixed=record('repaired',compile(repair));
      const restored=parse(fixed.bytes,strict);
      assert.equal(lookup(restored),undefined);
      assert.equal(restored.model.catalog.entries.XXFieldProbe,true);
      assert.deepEqual(inspect(restored,pointer,schema),before);
      savedCopy={retained:kept.hash,repaired:fixed.hash};
    }
    writeFileSync(join(out,schema+'-'+key+'.json'),JSON.stringify({file,schema,key,n,path,base:source.hash,
      version:tree.source.effectiveVersion,source:saved.source,warning,input:raw.hash,untouched:untouched.hash,
      imported:imported.objectNodes.get(label).source,strictRejection:code,editorRejection:code,before,...savedCopy},null,2));
  });
}
const style={DS:'color: red',RV:'<p>unused</p>'};
const attributes={...style,Q:2};
exercise('F074','FieldBtnCheckbox',9,attributes);
exercise('F074','FieldBtnRadio',10,style);
exercise('F074','FieldBtnPush',14,attributes);
exercise('F074','FieldSig',13,attributes);
exercise('F003','AnnotLink',71,{Path:[[[40,272],[80,300],[88,323]]]});
exercise('F003','AnnotPolygon',21,{LE:[name('Diamond'),name('OpenArrow')]});
exercise('F003','AnnotPolyLine',26,{BE:dict({S:name('C'),I:1})});
exercise('F124','AnnotPopup',8,{AP:dict({N:ref(14)}),AS:name('Visible')});
exercise('F044','ActionLaunch',36,{Mac:dict({F:'unopened'}),Unix:dict({F:'unopened'})});
exercise('F070','FilterCCITTFaxDecode',6,{Blackls1:true},['DecodeParms']);
exercise('F043','OptContentCreatorInfo',9,{SubType:name('Design')},['Usage','CreatorInfo']);
exercise('F200','SignatureBuildDataSigQDict',9,{V:1.5},['Prop_Build','SigQ']);
exercise('F007','DocTimeStamp',12,{
  Cert:'test',Reference:[dict({Type:name('SigRef'),TransformMethod:name('FieldMDP'),
    TransformParams:dict({Type:name('TransformParams'),Action:name('All')})})],
  Changes:[1,0,0],R:1,Prop_AuthTime:5,Prop_AuthType:name('PIN'),
});
exercise('F133','CIDFontDescriptorMetrics',8,{CharSet:'/A/B'});
exercise('F133','FontCIDType0',6,{CIDToGIDMap:name('Identity'),ToUnicode:unicode});
exercise('F057','FontCIDType2',10,{ToUnicode:unicode});
exercise('F121','FontDescriptorTrueType',20,{FontFile:type1});
exercise('F133','FontDescriptorCIDType0',7,{FontFile:type1});
exercise('F116','FontDescriptorCIDType2',18,{FontFile:type1});
const trailing={Length2:17,Length3:4};
exercise('F116','FontFile2',21,{...trailing,Subtype:name('Type1C')});
exercise('F057','FontFile3OpenType',17,trailing);
exercise('F112','FontFileType1',5,{Subtype:name('Type1C')});
exercise('F169','FontFile3CIDType0',5,{Length1:1,...trailing});
exercise('F057','FontFile3Type1',20,{Length1:1,...trailing});
test('radio /Q preserved as a legacy declaration',()=>{
  const ast=original('F150');
  assert.equal(ast.model.resolve(ref(8)).entries.Q,1);
  assert.deepEqual(compile(ast),witness('F150'));
});

after(() => verify('restricted', out));
