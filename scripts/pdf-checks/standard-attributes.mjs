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
import {installed} from '../document-check.mjs';
import {testedFields} from './support/standard-field-cases.mjs';
import {witness} from './support/standard-sources.mjs';
import {verify} from './support/standard-verify.mjs';
import assert from 'node:assert/strict';
import {readFileSync, writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {engine, compile, out, save, parse, sha} from './support/runtime.mjs';
import {apply, ref, dict, name, obj, entries, patch, strict} from './support/standard-session.mjs';
const {extractPdfLogicalStructure:structure}=await engine('document/pdfLogicalStructure');
const {pdfStructureAttribute:get}=await engine('document/pdfEffectiveAttributes');
const {readPdfDocumentBuffer:view}=await engine('pdfEngine');
const {createPdfIncrementalUpdate:forge}=await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const bytes=witness;
const open=id=>strict(bytes(id));
const map=(value)=>value?.kind==='name'?value.value:Array.isArray(value)?value.map(map):value;
function write(data) {
  const digest=sha(data),file=join(out,digest+'.pdf');
  writeFileSync(file,data);
  const saved=readFileSync(file);
  assert.equal(sha(saved),digest);
  return {digest,saved};
}
const base=open('F025'),app=await view('tagged.pdf',bytes('F025'));
const marks=app.pages[0].markedContent;
const presets={
  BaselineShift:[2,1],BlockAlign:['After','Before'],BorderColor:[[[1,0,0],[0,1,0],[0,0,1],[.5,.5,.5]],[.2,.2,.4]],
  BorderThickness:[[1,2,3,4],1],Color:[[1,.4,0],[0,1,.1]],EndIndent:[24,5],GlyphOrientationVertical:['Auto',-90],
  InlineAlign:['Start','End'],LineHeight:['Auto','Normal'],ListNumbering:['LowerRoman','UpperAlpha'],
  RubyAlign:['End','Start'],RubyPosition:['After','Inline'],StartIndent:[24,13],TBorderStyle:[['Solid','Dotted','Dashed','None'],'Double'],
  TPadding:[2,3],TextAlign:['End','Center'],TextDecorationColor:[[.2,.5,.9],[.9,.2,.4]],TextDecorationThickness:[2,1.5],
  TextDecorationType:['LineThrough','Overline'],TextIndent:[25,10],TextPosition:['Normal','Sub'],WritingMode:['RlTb','TbRl'],
  ColSpan:[1,1],RowSpan:[1,1],NoteType:['Endnote','None'],Type:['Layout','Page'],
};
const encode=v=>typeof v==='string'? name(v):Array.isArray(v)?v.map(encode):v;
const defaults={BaselineShift:0,BlockAlign:'Before',BorderColor:[.11,.19,.3],BorderThickness:0,
  ColSpan:1,RowSpan:1,Color:[.11,.19,.3],EndIndent:0,GlyphOrientationVertical:'Auto',InlineAlign:'Start',
  LineHeight:'Normal',ListNumbering:'None',NoteType:'None',RubyAlign:'Distribute',RubyPosition:'Before',
  StartIndent:0,TBorderStyle:'None',TPadding:0,TextAlign:'Start',TextDecorationColor:[.11,.19,.3],
  TextDecorationThickness:1,TextDecorationType:'None',TextIndent:0,TextPosition:'Normal',WritingMode:'LrTb'};
const owners={ColSpan:'Table',RowSpan:'Table',ListNumbering:'List',NoteType:'FENote',Type:'Artifact'};
const cases=await testedFields('attributes');
const performed=new Set();
for(const item of cases) {
  const {key,id,rule}=item;
  assert.equal(item.schema,'StructureAttributesDict');
  assert.equal(sha(bytes(item.file)),item.sample);
  assert.ok(!performed.has(id));
  performed.add(id);
  const first=map(item.before.value);
  const source=open(item.file),originals=structure(source.model);
  const byRef=originals.elements.find(e=>e.ref===item.at.container || e.attributes?.some(attr=>attr.ref===item.at.container));
  assert.ok(byRef,key);
  if(key==='O') {
    assert.ok(byRef.attributes.some(attr=>attr.owner===first));
    // Exercise a missing owner and an independent private owner on an unsigned table.
    const variants=[];
    for (const owner of ['Table','CustomProducer',null]) {
      const fields={RowSpan:1,...(owner?{O:name(owner)}:{})};
      const change={objects:[patch(base,20,{A:dict(fields)})]};
      const check={...rule,owner:ref(20),path:['A','O']};
      if(!owner) assert.throws(()=>apply(base,change,[check]),{code:'pdf-field.missing-required'});
      const {digest,saved}=write(owner?compile(apply(base,change,[check])):forge(base.model,change));
      const element=structure(strict(saved).model).elements.find(e=>e.ref==='20:0');
      assert.equal(element.attributes[0].owner,owner??undefined);
      assert.equal(get(element,'Table','RowSpan').origin,owner==='Table'?'A':'default');
      variants.push({owner,digest,fields:element.attributes});
    }
    save(id,{key,id,variants});
    continue;
  }
  const owner=owners[key]??'Layout';
  const raw=get(byRef,owner,key);
  assert.deepEqual(raw.value,first,key);
  let [sample,root,child,parent]=
    key==='ListNumbering'?['F097',6,15,7]:key==='NoteType'?['F214',10,15,11]:key==='Type'?['F128',25,28,27]:
    ['ColSpan','RowSpan','BlockAlign','InlineAlign','TBorderStyle','TPadding'].includes(key)?['F025',4,20,18]:
    key.startsWith('Ruby')?['F025',4,12,11]:['TextPosition','TextDecorationType','BaselineShift'].includes(key)?
    ['F025',4,10,9]:['F025',4,9,6];
  const style=sample==='F025'?marks.find(item=>item.elementIds?.includes('struct:'+child+':0'))?.initialStyle:undefined;
  const input=open(sample),rootRef=input.model.catalog.entries.StructTreeRoot;
  assert.equal(rootRef.objectNumber,root);
  const [middle,top]=presets[key],omit=defaults[key];
  const inherited=!['NoteType','Type','ColSpan','RowSpan','BaselineShift','BorderColor','TextDecorationType'].includes(key);
  const prop=(value,who=owner)=>dict({O:name(who),[key]:encode(value)});
  const test={...rule,owner:ref(child),path:['A',key]};
  if(key==='TextDecorationType') assert.deepEqual(test.alternatives[0].values,['None','Underline','Overline','LineThrough']);
  if (key==='TPadding') test.alternatives=[...test.alternatives,{type:'integer',minimum:0}];
  if (key==='LineHeight') test.alternatives=[...test.alternatives,{type:'name',values:['Normal','Auto']}];
  const variants=[];
  const plain=entries(input,child);
  const changed=(which)=>{
    const childEntries={...plain},parentEntries={...entries(input,parent)};
    const rootEntries={...entries(input,root)};
    childEntries.A=dict({O:name(owner)});delete childEntries.C;delete parentEntries.A;
    const extra=[];
    if (which!=='absent' && !['NoteType','Type','ColSpan','RowSpan','BaselineShift','BorderColor'].includes(key)) parentEntries.A=prop(first);
    if (['direct','class'].includes(which)) {
      rootEntries.ClassMap=dict({Measure:prop(middle)});
      childEntries.C=[name('Measure'),0];
    }
    if (which==='not-inherited') parentEntries.A=prop(first);
    if (which==='direct') childEntries.A=prop(top);
    if (which==='private') childEntries.A=prop(top,'ExtraProducer');
    if (which==='invalid') childEntries.A=prop(first,owner==='Layout'?'Table':'Layout');
    if (which==='broken') childEntries.P=ref(1);
    if (which==='indirect') {
      childEntries.A=dict({O:name(owner),[key]:ref(930)});
      extra.push(obj(930,encode(first)));
    }
    if (which==='nested') {
      // A direct inline parent allows text decoration to propagate in PDF 2.
      parentEntries.S=name('Span');
    }
    return {objects:[obj(child,dict(childEntries)),obj(parent,dict(parentEntries)),obj(root,dict(rootEntries)),...extra]};
  };

  const fallback=omit===undefined?'absent':/Color$|^TextDecorationThickness$/u.test(key)?'content':'default';
  for (const [variant,origin,expected] of [
    ['direct','A',top],['class','C',middle],['absent',fallback,omit],['indirect','A',first],
    ...(inherited?[['parent','inherited',first],['broken',fallback,omit]]:[]),
    ...(['BaselineShift','BorderColor'].includes(key)?[['not-inherited',fallback,omit]]:[]),
    ...(key==='TextDecorationType'?[['block',fallback,omit],['nested','inherited',first]]:[]),
    ['invalid',inherited?'inherited':fallback,inherited?first:omit],
    ['private',inherited?'inherited':fallback,inherited?first:omit],
  ]) {
    const mutation=changed(variant);
    const negative=variant==='invalid'||variant==='broken'||(variant==='private'&&key==='NoteType');
    const constrained=variant==='invalid'||(variant==='private'&&key==='NoteType');
    if(constrained) assert.throws(()=>apply(input,mutation,[test]),{code:'pdf-field.not-applicable'});
    const options={strictSyntax:true,strictPageTree:true,fieldRules:[test]};
    const next=negative?undefined:apply(input,mutation,[test]);
    const {digest,saved}=write(negative?forge(input.model,mutation):compile(next));
    const reopened=parse(saved,options);
    if(constrained) {
      assert.ok(reopened.diagnostics.some(d=>d.code==='pdf-field.not-applicable'));
      assert.throws(()=>parse(saved,{...options,strictFields:true}),{code:'pdf-field.not-applicable'});
    }
    const inspect=ast=>{
      const element=structure(ast.model).elements.find(e=>e.ref===child+':0');
      const data=get(element,owner,key,key==='NoteType',style);
      if(variant==='broken') assert.equal(element.mismatchedParent,true);
      assert.equal(data.origin,origin,key+' '+variant+' '+JSON.stringify(data));
      assert.deepEqual(data.value,expected,key+' '+variant);
      if(variant==='indirect') assert.equal(element.attributes[0].values[key].ref,'930:0');
      if(origin==='C') assert.equal(data.via.className,'Measure');
      if(origin==='inherited') assert.equal(data.via.element,'struct:'+parent+':0');
      if(key==='NoteType') assert.equal(element.noteType,expected);
      return data;
    };
    const after=inspect(reopened);
    if (next) assert.deepEqual(inspect(next),after);
    variants.push({variant,after,digest,diagnostics:reopened.diagnostics,revision:next?.revision,
      span:reopened.objectNodes.get(child+' 0').source.objectSpan});
  }
  assert.deepEqual(get(byRef,owner,key),raw);
  const evidence={id,key,file:item.file,raw,sample,child,parent,root,owner,variants,style};
  if(key==='BorderColor'||key==='TextDecorationType'||key==='BaselineShift') {
    const v17=open('F147'),more=dict({Type:name('StructElem'),S:name('Document'),K:ref(12),P:ref(11),A:prop(first)});
    const child17={...entries(v17,12),P:ref(915)};
    const patch17={objects:[obj(915,more),patch(v17,11,{K:ref(915)}),obj(12,dict(child17))]};
    const {digest,saved}=write(forge(v17.model,patch17));
    const result=get(structure(strict(saved).model).elements.find(e=>e.ref==='12:0'),owner,key);
    assert.equal(result.origin,key==='BorderColor'?'inherited':'default');
    evidence.legacy={digest,result};
  }
  save(id,evidence);
  console.log(id,key,variants.length);
}
assert.equal(performed.size,27);
verify('attributes',out);
