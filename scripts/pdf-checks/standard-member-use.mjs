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
import {testedFields} from './support/standard-field-cases.mjs';
import {witness} from './support/standard-sources.mjs';
import {verify} from './support/standard-verify.mjs';
import assert from 'node:assert/strict';
import {readFileSync, writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {fixtures, engine, out, save, sha, compile} from './support/runtime.mjs';
import {strict, apply, name, obj} from './support/standard-session.mjs';
const {readPdfAstField:read}=await engine('document/pdfAstFields');
const {extractTransition}=await engine('document/pdfTransitionStructure');
const {readPdfMeasurementDefinition}=await engine('document/pdfAnnotationMeasurement');
const {extractPdfAnnotationBorderStyle:border,extractPdfAnnotationBorderEffect:effect}=await engine('document/pdfAnnotationAppearanceDetails');
const {pdfActiveMember:active}=await engine('document/pdfFieldUse');
const {applyPdfPredictor}=await engine('filters/pdfPredictors');
const families={
  FilterCCITTFaxDecode:['fax','EndOfLine',false],FilterFlateDecode:['predictor','Predictor',1],FilterLZWDecode:['predictor','Predictor',1],
  SoftMaskAlpha:['softMask','S',name('Luminosity')],BorderEffect:['effect','S',name('S')],BorderStyle:['border','S',name('S')],
  MeasureRL:['calibration','Y',null],Transition:['transition','S',name('Dissolve')],CollectionSplit:['collectionSplit','Direction',name('N')],
  FloatingWindowParameters:['floatingWindow','T',false],PaperMetaData:['paperCode','Symbology',name('QRCode')],
  '3DAnimationStyle':['modelAnimation','Subtype',name('None')],'3DRenderMode':['renderMode','Subtype',name('Solid')],
  '3DCrossSection':['crossSection','IV',false],'3DView':['modelView','MS',null],
  RichMediaAnimation:['richAnimation','Subtype',name('None')],MediaPlayers:['players','MU'],
};
const raw=o=>Array.isArray(o)?o:o.kind==='stream'?o.dict.entries:o.entries;
function edit(value,path,selector,replacement) {
  const fields=Array.isArray(value)?[...value]:{...raw(value)};
  if(path.length) fields[path[0]]=edit(fields[path[0]],path.slice(1),selector,replacement);
  else if(replacement==null)delete fields[selector];
  else fields[selector]=replacement;
  if(Array.isArray(fields))return fields;
  if(value.kind==='stream')return {...value,dict:{...value.dict,entries:fields}};
  return {...value,entries:fields};
}
const cases=await testedFields('member-use');
const seen=new Set();
for(const t of cases){
  const {key,schema,file,id}=t;
  assert.ok(!seen.has(id));seen.add(id);
  const input=witness(file);
  assert.equal(sha(input),t.sample);
  const a=strict(input),fields=t.rule.path.slice(0,-1),owner=t.rule.owner;
  const container=ast=>fields.reduce((node,k)=>raw(node)[k],ast.model.resolve(owner));
  const body=raw(container(a));
  const [family,trigger,control]=schema==='Projection'?key==='F'?['projection','CS',name('ANF')]:
    ['projection','Subtype',name(['OB','OS'].includes(key)?'P':'O')]:families[schema];
  const rule={...t.rule,memberFamily:family};
  const original=body[trigger];
  const init=read(a,rule);
  const primary=schema!=='SoftMaskAlpha';
  const inspect=(ast,want)=>{
    const result=read(ast,rule);
    assert.equal(result.active,want,id+' '+JSON.stringify(result.diagnostic));
    assert.deepEqual(result.raw,init.raw);
    const nested=container(ast);
    const resolve=value=>ast.model.resolve(value);
    const get=k=>resolve(raw(nested)[k]);
    const effective=active(family,key,get);
    if(want)assert.deepEqual(effective,result.value);
    else assert.equal(effective,undefined);
    let view;
    if(family==='transition') {
      view=extractTransition(ast.model,nested);
      const member={B:'opaque',Dm:'axis',SS:'scale',M:'motion'}[key];
      const expected=want?result.value:t.rule.defaultValue;
      assert.equal(view[member],expected?.value??expected);
    }
    if(family==='effect'||family==='border') {
      view=(family==='effect'?effect:border)(ast.model,nested);
      assert.deepEqual(view[family==='effect'?'intensity':'dashPattern'],effective);
    }
    if(family==='calibration') {
      view=readPdfMeasurementDefinition(nested,resolve);
      assert.equal(view.verticalToHorizontal,effective);
      assert.equal(!!view.hasVerticalCalibration,want);
    }
    if(family==='predictor'&&!want) {
      const seed=Buffer.from([55,40,215,33,8,1,99]);
      assert.deepEqual(applyPdfPredictor(seed,nested),seed);
      view={unfiltered:sha(seed)};
    }
    return {active:result.active,selector:raw(nested)[trigger],view};
  };
  const before=inspect(a,primary);
  const replacement=family==='players'?body.A:control;
  const probes=[];
  const values=[replacement];
  if(family==='fax')values.push(-1);
  if(family==='renderMode')values.push(...['Transparent','ShadedWireframe','ShadedVertices'].map(name));
  if(family==='modelView')values.push(null);
  for (const [i,value] of values.entries()) {
    const selector=family==='fax'&&i===1?'K':family==='modelView'&&i===1?'P':trigger;
    const mutate=(ast,selection)=>apply(ast,{objects:[obj(owner,edit(ast.model.resolve(owner),fields,selector,selection))]},[rule]);
    const disabled=mutate(a,value);
    const pathTo=(ast,expected)=>{
      const data=compile(ast),token=sha(data),path=join(out,token+'.pdf');
      writeFileSync(path,data);
      const reopened=strict(readFileSync(path));
      const observed=inspect(reopened,expected);
      assert.deepEqual(inspect(ast,expected),observed);
      return {token,reopened,observed};
    };
    const flip=pathTo(disabled,!primary);
    const reverse=pathTo(mutate(flip.reopened,body[selector]),primary);
    assert.deepEqual(reverse.observed,before);
    probes.push({selector,changed:flip.token,restored:reverse.token,after:flip.observed,original:body[selector],value});
  }
  save(id,{id,file,source:t.sample,owner,path:fields,key,schema,rule,before,probes,family});
  console.log(id,key,probes.length);
}
assert.equal(seen.size,33);
verify('member-use',fixtures,out);
