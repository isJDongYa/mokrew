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
import {ref, name, dict} from './support/standard-session.mjs';
import sources from './support/standard-sources.json' with { type: 'json' };
import {witness} from './support/standard-sources.mjs';
import assert from 'node:assert/strict';
import {readFileSync, writeFileSync, mkdirSync} from 'node:fs';
import {join} from 'node:path';
import {compile, engine, out, parse, sha} from './support/runtime.mjs';
const {createAuthoredPdfAst:fresh}=await engine('document/pdfDocumentAst');
const fields=o=>o.kind==='stream'?o.dict.entries:o.kind==='dict'?o.entries:o;
const load=file=>JSON.parse(readFileSync(file));
const manifest=Object.create(null);
const inputs=new Map();
for(const root of process.argv.slice(2)) {
  const {passed, incomplete}=load(join(root,'summary.json'));
  assert.deepEqual(incomplete,[]);
  assert.deepEqual(Object.keys(load(join(root,'independent.json')).passed).sort(),passed);
  for(const id of passed) {
    assert.match(id,/^PDF-S\d+-\d+$/u);
    const record=load(join(root,id+'.json'));
    assert.equal(record.id,id);
    assert.equal(record.sample,sources[record.file].sha256);
    const rows=inputs.get(record.file)??[];
    if (!rows.some(r=>r.schema===record.schema)) rows.push(record);
    inputs.set(record.file,rows);
  }
}

function emit(entries,version,ancestors,context,additions={}) {
  const objects=[],remap=new Map();
  let serial=1;
  function reserve(value) {
    const next=ref(serial++);
    objects.push({ref:next,value});
    return next;
  }
  function copy(v) {
    if (v?.kind==='ref') {
      const id=v.objectNumber+':'+v.generationNumber;
      if (remap.has(id)) return remap.get(id);
      const source=context.resolve(v);
      assert.notEqual(source,undefined,id);
      if (source?.entries?.Type?.value==='Page')return ref(3);
      const slot=objects.length,target=reserve(null);
      remap.set(id,target);
      objects[slot].value=copy(source);
      return target;
    }
    if (v?.kind==='dict') return dict(Object.fromEntries(Object.entries(v.entries).map(([k,item])=>[k,copy(item)])));
    if (v?.kind==='stream') {
      const {Length,...remaining}=v.dict.entries;
      return {...v,dict:copy(dict(remaining))};
    }
    return Array.isArray(v)?v.map(copy):v;
  }
  const catalog={Type:name('Catalog'),Pages:ref(2),XXContainers:[],...(Number(version)===2?{Version:name('2.0')}:{})};
  const root=reserve(dict(catalog));
  reserve(dict({Type:name('Pages'),Count:1,Kids:[ref(3)]}));
  reserve(dict({Type:name('Page'),Parent:ref(2),Resources:dict({}),MediaBox:[0,0,320,400]}));
  if (additions.Extensions)catalog.Extensions=copy(additions.Extensions);
  if (additions.Metadata)catalog.Metadata=copy(additions.Metadata);
  if (additions.Extra)entries.push(...additions.Extra(reserve,catalog,objects));
  const cases=[];
  for(const {schema,source,extras={},built=false} of entries) {
    const value=built?source:copy(source);
    if (schema==='ArrayOfViewParams') {
      const first=value[0].entries;
      first.Instance=reserve(first.Instance);
    }
    if (schema==='ArrayOfRichMediaConfiguration') {
      const config=objects[value[0].objectNumber-1].value.entries;
      config.Instances=config.Instances.map(item=>{
        const {Scene,...values}=item.entries;
        return reserve(dict(values));
      });
    }
    if (schema==='AnnotRichMedia') {
      const media=objects[value.entries.RichMediaContent.objectNumber-1].value;
      const entries=media.entries;
      for (const id of entries.Configurations??[]) {
        const config=objects[id.objectNumber-1].value.entries;
        config.Instances=config.Instances.map(item=>{
          if(item.kind==='ref')return item;
          const {Scene,...rest}=item.entries;
          return reserve(dict(rest));
        });
      }
    }
    if (schema==='ArrayOfFields') {
      for (const field of value) delete objects[field.objectNumber-1].value.entries.CA;
    }
    if (schema==='AppearanceTrapNetSubDict') {
      const trap=objects[value.entries.Active.objectNumber-1].value.dict.entries;
      trap.TrapRegions=trap.TrapRegions.map(item=>reserve(dict({TP:item.entries.TP})));
    }
    const parent=dict({XXSchema:name(schema),XXValue:value,...copy(dict(extras)).entries});
    catalog.XXContainers.push(reserve(parent));
    cases.push(schema);
  }
  const bytes=compile(fresh(objects,root)),digest=sha(bytes);
  const reopened=parse(bytes,{strictPageTree:true,strictSyntax:true,repairPageTree:false});
  assert.equal(reopened.source.effectiveVersion,version);
  assert.deepEqual(reopened.source.crossReferenceRepairs,[]);
  const file='pdf-typed-parent-'+digest.slice(0,14)+'.pdf';
  mkdirSync(join(out,'fixtures'),{recursive:true});
  writeFileSync(join(out,'fixtures',file),bytes);
  assert.equal(sha(readFileSync(join(out,'fixtures',file))),digest);
  manifest[digest]={version,file,cases,ancestors};
}

for (const [file,templates] of inputs) {
  const {sha256:checksum}=sources[file];
  const bytes=witness(file);
  assert.equal(sha(bytes),checksum);
  const {model}=parse(bytes,{strictSyntax:true,strictPageTree:true,repairPageTree:false});
  const parent=[];
  const additions={};
  for (const {rule,schema,key} of templates) {
    let source=model.resolve(rule.owner);
    for(const part of rule.path.slice(0,-1))source=fields(source)[part];
    const extras={};
    if (Array.isArray(source) && key==='*') {
      source=source.slice(0,rule.path.at(-1)+1);
      if(schema==='ArrayOfArraysXPTSValues')extras.Names=Array.from({length:model.resolve(source[0]).length},(_,i)=>name(['LAT','LON','ALT'][i]??'Other'));
    }
    if (schema==='Annot3D') {
      const units=dict({DSm:1,DSn:1,DU:'m',TSm:1,TSn:1,TU:'m',USm:100,USn:1,UU:'cm'});
      if(templates[0].before.version===2)source=dict({...source.entries,'3DU':units});
    }
    if (schema==='ArrayOfViewParams') {
      source=[dict({Instance:dict({Type:name('RichMediaInstance'),Subtype:name('Video'),
        Asset:dict({Type:name('Filespec'),F:'clip.mp4',UF:'clip.mp4'})}),Data:'{}'})];
    }
    if (schema==='ArrayOfNamesForEnforce')extras.PrintScaling=name('None');
    if (schema==='_UniversalDictionary')source=dict({XXNote:31});
    if (schema==='DPM')source=dict({Mail_CopyNumber:42});
    if (schema==='ArrayOfDecodeParams')extras.Filter=[name('FlateDecode')];
    if (schema==='ArrayOfRichMediaCuePoints') {
      const first=model.resolve(source[0]);
      source=[dict({...first.entries,A:dict({S:name('GoTo'),D:[model.getPages()[0].pageRef,name('Fit')]})})];
    }
    if (schema==='_UniversalArray')source=[dict({XXPage:1})];
    if (rule.extension?.prefix && !rule.minVersion) {
      const prefix=rule.extension.prefix;
      const declared=model.resolve(model.catalog.entries.Extensions).entries[prefix];
      additions.Extensions=dict({...additions.Extensions?.entries,[prefix]:declared});
    }
    if (rule.extension?.profile && rule.minVersion>Number(templates[0].before.version)) additions.Metadata=model.catalog.entries.Metadata;
    parent.push({schema,source,extras});
  }
  emit(parent,templates[0].before.version===2?'2.0':'1.7',[{file,checksum}],model,additions);
}

emit([], '2.0',[],null,{Extra:(reserve,catalog,objects)=>{
  const ocg=reserve(dict({Type:name('OCG'),Name:'Labels'}));
  const trap=reserve(dict({TP:name('LineArt')}));
  const bead=dict({Type:name('Bead'),P:ref(3),R:[10,20,30,40]});
  const b=reserve(bead),thread=reserve(dict({Type:name('Thread'),F:b}));
  const companion=reserve(dict({Type:name('Bead'),V:b,N:b,P:ref(3),R:[32,20,42,40]}));
  Object.assign(bead.entries,{V:companion,N:companion,T:thread});
  catalog.XXPeers=dict({Bead:companion});
  const other=reserve(dict({Type:name('Page'),Parent:ref(2),MediaBox:[0,0,320,400],Resources:dict({})}));
  objects[1].value.entries.Kids.push(other);
  objects[1].value.entries.Count++;
  for (const [page,ink] of [[ref(3),'Black'],[other,'Cyan']]) {
    objects[page.objectNumber-1].value.entries.SeparationInfo=dict({Pages:[ref(3),other],DeviceColorant:name(ink)});
  }
  catalog.XXPeers.entries.Plate=other;
  const declaration=dict({Type:name('DeveloperExtensions'),BaseVersion:name('2.0'),ExtensionLevel:1});
  return Object.entries({
    ArrayOfNavigatorLayoutNames:[name('Tree')],
    ArrayOfOptContentOrders:['Layers',ocg],ArrayOfBeads:[b],ArrayOfPages:[ref(3)],
    ArrayOfSignatureReferences:[dict({Type:name('SigRef'),TransformMethod:name('DocMDP'),DigestMethod:name('SHA256')})],
    ArrayOfSourceInformation:[dict({AU:'https://example.invalid/page'})],
    ArrayOfTrapRegions:[trap],
    ArrayOfURLs:[dict({Type:name('Filespec'),FS:name('URL'),F:'https://example.invalid/target'})],
    ArrayOfDevExtensions:[declaration],Extensions:dict({XXTest:declaration}),
    Data:dict({LastModified:'D:20261218073000Z',LocalData:2}),
  }).map(([schema,source])=>({schema,source,built:true,extras:schema==='ArrayOfDevExtensions'?{XXPrefix:name('XXTest')}:{}}));
}});
writeFileSync(join(out,'containers.json'),JSON.stringify(manifest,null,2));
console.log(Object.keys(manifest).length,'independent parents',Object.values(manifest).reduce((sum,x)=>sum+x.cases.length,0),'models');
