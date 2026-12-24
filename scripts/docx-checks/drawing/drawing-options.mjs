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
import { installed, buildId, packageFile, documentCheck } from '../../document-check.mjs';
import { loadIsoCatalog } from '../../check-docx-iso-catalog.mjs';
const files=documentCheck('docx', 'drawing-options');
const out=files.output;
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {join} from 'node:path';
import {readFileSync,writeFileSync} from 'node:fs';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
import {chartPart,book} from '../../docx-chart-axis-cases.mjs';
import {drawingColorCases} from './drawing-color-cases.mjs';
import {drawingSceneCases} from './drawing-scene-cases.mjs';
import {drawingGeometryCases} from './drawing-geometry-cases.mjs';
import {drawingEffectCases} from './drawing-effects-cases.mjs';
import {drawingThemeCases,drawingOverrideCases} from './drawing-theme-cases.mjs';
import {drawingTextCases} from './drawing-text-cases.mjs';

const fx=join(files.root,'__echoink_document_fixtures__','docx');
const docx='docx-45-pressure-trends-during-drawdown.docx',donor='docx-01-operations-handbook.docx';
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const build=buildId;
const charts=s=>s.ast().word.blocks.flatMap(b=>b.runs??[]).map(r=>r.image).filter(d=>d?.drawingKind==='chart');
const update=(drawingId,values)=>({kind:'word.updateChart',drawingId,...values});
const properties=drawingOptions=>update('11',{drawingOptions});
const doc='word/document.xml',link='word/charts/_rels/inspection-pressure.xml.rels';
const image='word/media/bullet.png';
const theme='word/theme/theme1.xml',themeType='application/vnd.openxmlformats-officedocument.theme+xml';
const chartType='application/vnd.openxmlformats-officedocument.drawingml.chart+xml';
const override='word/theme/themeOverride1.xml';
const overrideType='application/vnd.openxmlformats-officedocument.themeOverride+xml';
function themeParts(parts,family,isOverride=false){
  const namespace=family==='strict'?'http://purl.oclc.org/ooxml/officeDocument/relationships':
    'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const key=isOverride?link:'word/_rels/document.xml.rels',types='[Content_Types].xml';
  const target=isOverride?override:theme;
  const contentType=isOverride?overrideType:themeType;
  const reference=isOverride?'<Relationship Id="rOverrides" Type="'+namespace+'/themeOverride" Target="../theme/themeOverride1.xml"/>':
    '<Relationship Id="rTheme" Type="'+namespace+'/theme" Target="theme/theme1.xml"/>';
  const rels=strFromU8(parts[key]).replace('</Relationships>',reference+'</Relationships>');
  const xml=strFromU8(parts[types]).replace('</Types>','<Override PartName="/'+target+'" ContentType="'+contentType+'"/></Types>');
  assert.ok(rels.includes(reference)&&xml.includes(contentType));
  return {...parts,[key]:strToU8(rels),[types]:strToU8(xml)};
}
function pack(parts){return Buffer.from(zipSync(parts,{level:1,mtime:new Date(2025,0,1)}))}
function sample(name,expected){
  const copy=join(out,name),bytes=readFileSync(join(fx,name));
  assert.ok(sha(bytes).startsWith(expected));
  writeFileSync(copy,bytes);
  return readFileSync(copy);
}
function history(s,command){
  const before=s.ast(),prior=s.save();
  const result=s.apply(command);
  assert.ok(result.changed);
  const after=s.ast(),edited=s.save();
  assert.notEqual(before,after);
  assert.ok(s.undo());assert.equal(s.ast(),before);assert.deepEqual(s.save(),prior);
  assert.ok(s.redo());assert.equal(s.ast(),after);assert.deepEqual(s.save(),edited);
  return {bytes:edited,changed:result.changedParts};
}
function refuse(s,command){
  const before=s.ast(),prior=s.save(),state=s.state();
  assert.throws(()=>s.apply(command));
  assert.equal(s.ast(),before);assert.deepEqual(s.state(),state);assert.deepEqual(s.save(),prior);
}
async function templates(source) {
  const model=open(join(out,docx),source);
  assert.ok(model.apply(update('11',{repairAxisIds:true})).changed);
  const series=[{name:'Control',categories:['North','South'],values:[42,39]}];
  const {bytes:transitional}=history(model,{kind:'word.insertChart',title:'Control',chartType:'bar',series,
    afterParagraphId:model.ast().word.blocks.find(b=>b.text?.startsWith('Batch 33')).id});
  const other=charts(model).find(d=>d.drawingId!=='11'),control={id:other.drawingId,part:other.partPath};
  let strict;
  const convert=await model.convertConformance('strict',bytes=>{strict=bytes});
  assert.ok(convert.ready,JSON.stringify(convert.issues?.slice(0,2)));
  model.close();
  return {control,files:{transitional,strict}};
}
function bulletParts(parts,picture){
  const xml=strFromU8(parts[chartPart]),ns=xml.match(/xmlns:r="([^"]+)"/u)[1];
  const rel='<Relationship Id="bullet" Type="'+ns+'/image" Target="../media/bullet.png"/>';
  const next=strFromU8(parts[link]).replace('</Relationships>',rel+'</Relationships>');
  assert.ok(next.includes(rel));
  const types='[Content_Types].xml';
  const xmlTypes=strFromU8(parts[types]).replace('</Types>','<Override PartName="/'+image+'" ContentType="image/png"/></Types>');
  return {...parts,[link]:strToU8(next),[image]:picture,[types]:strToU8(xmlTypes)};
}
function fieldsOf(s,test){
  if(test.theme)return s.ast().word.themePalette.drawingOptions;
  return charts(s).find(d=>d.drawingId==='11').chart.drawingOptions;
}
function point(s,key,test){
  const fields=fieldsOf(s,test);
  const offset=fields.findIndex(item=>item.key===key);
  assert.ok(offset>=0,'missing property '+key);
  const read=test.theme?s.read({scope:'fonts',offset,limit:1}).word.themeOptions:
    s.read({scope:'charts',id:'11',offset,limit:1}).word.chart.drawingOptions;
  assert.equal(read.total,fields.length);
  assert.deepEqual(read.items[0],fields[offset]);
  return read.items[0];
}
async function trial(family,test,template,control,iso){
  const {ids,name,xml,error,oldOnly,changes,readings,expected,guards,raw,asset}=test;
  const targetPart=test.theme?theme:test.override?override:chartPart;
  const contentType=test.theme?themeType:test.override?overrideType:chartType;
  const write=test.theme?drawingOptions=>({kind:'word.setDocumentTheme',drawingOptions}):properties;
  const input=pack({...template,[targetPart]:strToU8(xml)});
  const row={family,name,ids,targetPart,error,oldOnly,changes,raw,asset,forbidden:test.forbidden,stages:{}};
  const id=family+'-'+name;
  let s;
  async function cold(stage,bytes) {
    s?.close();
    const path=join(out,id+'-'+stage+'.docx');
    writeFileSync(path,bytes);const data=readFileSync(path);
    s=open(path,data);assert.deepEqual(s.save(),data);
    const changed=stage==='edit';
    const parts=unzipSync(data);
    assert.equal(s.ast().word.documentFamily,family);
    const target=strFromU8(parts[targetPart]);
    if(test.theme||test.override)assert.deepEqual(parts[chartPart],template[chartPart]);
    assert.equal(target,changed?expected:xml,stage+' unexpected XML change');
    for(const p of [link,book,doc,'word/_rels/document.xml.rels','[Content_Types].xml',...(asset?[image]:[])])
      assert.deepEqual(parts[p],template[p],p);
    const label=charts(s).find(c=>c.drawingId===control.id).chart.title;
    assert.equal(label,stage==='input'?'Control':'Control revised');
    const stamp={hash:sha(data),target:sha(parts[targetPart]),control:sha(parts[control.part]),book:sha(parts[book]),
      links:sha(parts[link]),...(asset?{image:sha(parts[image])}:{})};
    for(const [version,engine] of [['v2016',s],['v2026',iso]]) {
      if(!engine)continue;
      const result=version==='v2016'?await s.validateSchema(undefined,targetPart):
        engine.validateOoxmlSchema(new Map([[targetPart,parts[targetPart]]]),
          [{path:targetPart,contentType}],family);
      assert.equal(result.checkedParts,1);
      const invalid=error||version==='v2026'&&oldOnly;
      assert.equal(result.issueCount===0,!invalid,JSON.stringify(result.issues.slice(0,2)));
      stamp[version]=result.issues.map(i=>i.xpath);
      if(invalid)assert.ok(stamp[version].some(p=>p.includes(invalid)),String(invalid)+' vs '+stamp[version]);
      if(stage!=='input')assert.deepEqual(stamp[version],row.stages.input[version]);
    }
    if(changes||readings){
      stamp.items=[];
      for(const field of [...(changes??[]),...(readings??[])]){
        if(changed&&field.removed){
          const projected=fieldsOf(s,test);
          assert.ok(!projected.some(x=>x.key===field.key));
          stamp.items.push({key:field.key,removed:true});continue;
        }
        const item=point(s,changed&&field.afterKey?field.afterKey:field.key,test);
        const value=changed&&field.value!==undefined?(field.after??field.value):field.expected;
        assert.equal(item.value,value,item.key);
        if(field.unit)assert.equal(item.unit,changed?(field.afterUnit??field.unit):field.unit,item.key);
        if(field.defaulted!==undefined)assert.equal(Boolean(item.defaulted),field.defaulted&&(!changed||field.value===undefined));
        assert.equal(item.issue,field.issue);
        if(field.readOnly!==undefined)assert.equal(Boolean(item.readOnly),field.readOnly);
        stamp.items.push(item);
      }
    }
    row.stages[stage]=stamp;
  }
  try{
    await cold('input',input);
    for(const invalid of test.forbidden??[])refuse(s,write([invalid]));
    if(guards) {
      const a=changes[0];
      if(test.theme)refuse(s,{...write([a]),colors:{accent1:'112233'}});
      for(const options of [[a,a],[],[a,{...a,key:'chartSpace.invalid'}],[{...a,expected:'stale'}],[{...a,value:123}],
        ...guards.map(value=>[{...a,value}])])refuse(s,write(options));
      row.denied=guards;
    }
    const near=history(s,update(control.id,{title:'Control revised'}));
    assert.deepEqual(near.changed,[control.part]);await cold('near',near.bytes);
    assert.equal(row.stages.input.target,row.stages.near.target);assert.notEqual(row.stages.input.control,row.stages.near.control);
    if(changes) {
      const direct=history(s,write(changes.map(({key,expected,value})=>({key,expected,value}))));
      assert.deepEqual(direct.changed,[targetPart]);await cold('edit',direct.bytes);
      assert.notEqual(row.stages.near.target,row.stages.edit.target);
      assert.equal(row.stages.near.control,row.stages.edit.control);
    }
  }finally{s?.close()}
  return row;
}
function keywords(family) {
  const name=family==='strict'?'Strict':'Transitional';
  const zip=unzipSync(readFileSync(packageFile('document/assets/ooxml-schemas/OfficeOpenXML-XMLSchema-')+name+'.zip'));
  const data=strFromU8(Object.entries(zip).find(([k])=>k.endsWith('dml-main.xsd'))[1]);
  return type=>{
    const start=data.indexOf('<xsd:simpleType name="ST_'+type+'"');
    assert.ok(start>=0,type);
    const values=[...data.slice(start,data.indexOf('</xsd:simpleType>',start)).matchAll(/<xsd:enumeration value="([^"]+)"/gu)].map(m=>m[1]);
    assert.ok(values.length>=2,type);return values;
  };
}
const smoke=/^(?:anchor-0|angle-wrap-bad0|bullet-style-1|no-autofit|pitch-2|height-0|lnSpc-pct-0|bullet-image|tab-overflow|override-order|override-color|theme-source|theme-full|theme-no-fonts|theme-map-0|theme-label-default|image-stack|fx-switch-target|fx-full-stack|image-id-absent|gradient-one-stop|curve-closed|shape-complete|line-width-0|shape-preset-1|scene-inverted|scene-with-extension|surface-with-extension|repeat-saturation|transform-gamma|skew-x-bad0|color-prstClr-0|extent-x-0)$/u;
async function checkDrawingOptions(iso) {

  const source=sample(docx,'7979e6e6903c'),imageDoc=sample(donor,'07aca519153f');
  const resources=unzipSync(imageDoc),picture=resources['word/media/image1.png'];assert.ok(picture);
  const {control,files}=await templates(source);
  const report={build:build(),input:sha(source),imageSource:sha(imageDoc),control,editions:iso?.expected,cases:[],errors:[]};
  const dump=()=>writeFileSync(join(out,'drawing.json'),JSON.stringify(report,null,2)+'\n');
  for (const [family,data]of Object.entries(files)){
    const parts=unzipSync(data),paint=bulletParts(parts,picture);
    const xml=strFromU8(parts[chartPart]),values=keywords(family);
    const groups={overrides:drawingOverrideCases,theme:drawingThemeCases,effects:drawingEffectCases,geometry:drawingGeometryCases,scene:drawingSceneCases,text:drawingTextCases,colors:drawingColorCases};
    const group=process.env.MOKREW_DRAWING_GROUP;
    if(group)assert.ok(Object.hasOwn(groups,group),'Unknown drawing suite '+group);
    const active=group?[groups[group]]:Object.values(groups);
    const all=active.flatMap(run=>run({family,xml,values,originalTheme:strFromU8(resources[theme])}));
    const overrides=all.some(test=>test.override)?themeParts(parts,family,true):undefined;
    const themed=all.some(test=>test.theme)?themeParts(parts,family):undefined;
    assert.equal(all.length,new Set(all.map(i=>i.name)).size,all.find((t,i)=>all.findIndex(v=>v.name===t.name)!==i)?.name);
    const filter=process.env.MOKREW_DRAWING_CASES;
    const subset=all.filter(t=>filter?new RegExp(filter,'u').test(t.name):iso||smoke.test(t.name));
    console.log(family,subset.length,'of',all.length);assert.ok(subset.length);
    for(const [n,sample]of subset.entries()) {
      try{report.cases.push(await trial(family,sample,sample.theme?themed:sample.override?overrides:sample.asset?paint:parts,control,iso))}
      catch(error){
        console.error(family,sample.name,error.message.slice(0,210));
        report.errors.push({family,name:sample.name,error:error.message.slice(0,210),at:error.stack.split('\n').find(s=>s.includes('/scripts/'))});
        if(report.errors.length>=12){dump();throw error}
      }
      if(n%75===0)dump();
    }
  }
  dump();
  assert.deepEqual(readFileSync(join(fx,docx)),source);assert.deepEqual(readFileSync(join(fx,donor)),imageDoc);
  assert.equal(report.build,build());assert.equal(report.errors.length,0);
  console.log(report.build,report.cases.length,'drawing cases');
}
const archives=process.env.MOKREW_DOCX_ISO_SCHEMAS;
await checkDrawingOptions(archives ? await loadIsoCatalog(archives) : undefined);
