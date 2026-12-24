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
import assert from 'node:assert/strict';
import { mkdtempSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { buildId, documentSamples, installed } from './document-check.mjs';
import { sha256 as sha } from './pptx-external-agent-roundtrip.mjs';
import { session } from './pptx-checks/support/deck.mjs';
import { applyWithHistory, archiveModes, editions, rejectEdit, validateParts, writeCopy } from './pptx-checks/support/native-edits.mjs';
import { verifyParts } from './pptx-checks/support/verify-parts.mjs';

assert.ok(process.argv[2], 'Pass the presentation schema catalog directory');
const assets = resolve(process.argv[2]);
const { fixtures, sample, output } = documentSamples('pptx','typed-properties');
const out = mkdtempSync(join(output, 'run-'));
const { createPptxDocumentSession: open } = await session();
const { validatePptxSchema } = await installed('growth.document.pptx/dist/engine/pptxRuntime/presentation/packageInspection.js');
const { readOoxmlArchive, writeOoxmlArchive, readArchiveText, writeArchiveText } = await installed('document/dist/opc/opc/package.js');
const independent = phase => verifyParts('typed-property-parts', [phase, assets, fixtures, out]);
const part='docProps/custom.xml';
const sources={P222:'pptx-strict-schema-language-reference.pptx',P223:'pptx-transitional-shared-property-owners.pptx'};
const guid='{D5CDD505-2E9C-101B-9397-08002B2CF9AE}';
const vector='variant i1 i2 i4 i8 ui1 ui2 ui4 ui8 r4 r8 lpstr lpwstr bstr date filetime bool cy error clsid'.split(' ');
const array='variant i1 i2 i4 int ui1 ui2 ui4 uint r4 r8 decimal bstr date bool cy error'.split(' ');
const kind='presentation.setCustomProperty';
const upper='18446744073709551615';
const custom=doc=>doc.ast().presentation.package.properties.custom;
const bytes=value=>Buffer.from(value).toString('base64');
const content=bytes('PPTX synthetic document property');

function commands(revision) {
  const after=revision===1;
  const text=after?'更改后 A & B':'初始值 7';
  const numeric=after?1:0;
  const data=after?content:bytes('fixture');
  const scalar={
    blob:data,oblob:data,empty:null,null:null,
    i1:after?127:-128,i2:after?32767:-32768,i4:after?2147483647:-2147483648,
    i8:after?'9223372036854775807':'-9223372036854775808',int:after?2147483647:-2147483648,
    ui1:after?255:0,ui2:after?65535:0,ui4:after?4294967295:0,ui8:after?upper:'0',uint:after?4294967295:0,
    r4:after?1.25:-0.25,r8:after?7e-8:-3.5,decimal:after?'1234567890123456789012345678.012300':'-1.5000',
    lpstr:text,lpwstr:text,bstr:text,date:after?'2028-02-29T12:01:02+07:30':'2026-01-18T12:00:00Z',
    filetime:after?'2030-02-28T12:01:02.000Z':'2026-01-18T12:00:00.000Z',bool:after,cy:after?'42.8500':'0.0000',
    error:after?'0xDEADBEEF':'0x800A03EC',stream:data,ostream:data,storage:data,ostorage:data,
    vstream:after?{text:data,version:guid}:{text:data},clsid:after?guid:'{00000000-0000-0000-0000-000000000000}',
  };
  const fields=Object.entries(scalar).map(([valueType,value])=>({kind,name:'Type '+valueType,valueType,value}));
  function element(type) {
    return type==='variant' ? {type,children:[{type:'ui8',text:after?upper:'0'}]} : {type,text:String(scalar[type])};
  }
  for (const [valueType,baseTypes] of [['vector',vector],['array',array]]) {
    for (const baseType of baseTypes) {
      const children=[element(baseType),element(baseType)];
      const value={baseType,children,...(valueType==='array'?{lBounds:numeric-1,uBounds:numeric}:{size:2})};
      fields.push({kind,name:'Container '+valueType+' '+baseType,valueType,value});
    }
  }
  fields.push({kind,name:'Mixed',valueType:'vector',value:{baseType:'variant',children:[
    {type:'variant',children:[{type:'vector',baseType:'bstr',children:[element('bstr')]}]},
    {type:'variant',children:[{type:'variant',children:[{type:'vstream',text:data,version:guid}]}]},
  ]}});
  return fields;
}

const bad=[
  ['i1',128],['i1',-129],['i2',32768],['i2',-32769],['i4',2147483648],['i8','9223372036854775808'],
  ['i8','-9223372036854775809'],['i8',Number.MAX_SAFE_INTEGER+1],['int','4294967295'],
  ['ui1',-1],['ui1',256],['ui2',65536],['ui4',4294967296],['ui8','18446744073709551616'],['uint',-1],
  ['r4','1e+45'],['r8',Number.POSITIVE_INFINITY],['decimal','1e+10'],['date','2026-02-29T00:00:00Z'],
  ['cy','-1.02'],['error','0x77'],['blob','%illegal'],['vstream',{text:content,version:'bad-guid'}],['clsid','bad-guid'],
  ['vector',{size:3,baseType:'i4',children:[{type:'i4',text:'1'}]}],
  ['array',{baseType:'i4',lBounds:-1,uBounds:0,children:[{type:'i4',text:'1'}]}],
  ['vector',{baseType:'i4',children:[{type:'i1',text:'12'}]}],
  ['vector',{baseType:'variant',children:[{type:'variant',children:[]}]}],
  ['array',{baseType:'ui8',lBounds:0,uBounds:0,children:[{type:'ui8',text:upper}]}],
  ['variant',{children:[{type:'lpstr',text:'forbidden'}]}],
  ['vector',{baseType:'unknown',children:[{type:'unknown',text:'X'}]}],
  ['empty','text'],['null',{children:[{}]}],['alien','text'],
];

const schema = doc => validateParts(doc,part);
function command(doc,operation) {
  const result=applyWithHistory(doc,operation);
  assert.ok(!JSON.stringify(result).includes(content));
  if (operation.kind===kind&&!operation.remove) assert.equal(doc.apply(operation).changed,false,operation.name);
}

function agent(session) {
  const summary=session.preview({view:'pptx-agent-ast',selector:{scope:'overview',detail:true,limit:100}}).pptx;
  assert.equal(summary.customProperties.total,custom(session).length);
  for (const item of summary.customProperties.items) {
    assert.deepEqual(Object.keys(item).sort(),['name','propertyId','valueType']);
  }
  assert.ok(!JSON.stringify(summary).includes(content));
}

for (const [id,name] of Object.entries(sources)) {
  const input=join(fixtures,'regressions/xsd-shared-properties',name);
  const raw=sample('regressions/xsd-shared-properties/'+name);
  test('Preserve unaddressable PIDs and private attributes '+id,async()=>{
    const source=readOoxmlArchive(raw);
    const xml=readArchiveText(source,part).replace(' name="HarborNotice"','').replace('pid="3"','pid="003"');
    for (const foreign of [false,true]) {
      const fragment='<vt:lpwstr'+(foreign?' xmlns:other="urn:pptx:fixture" other:ref="test-1"':'')+'>West window</vt:lpwstr>';
      writeArchiveText(source,part,xml.replace('<vt:lpwstr>West window</vt:lpwstr>',fragment));
      const doc=open(input,writeOoxmlArchive(source));
      try {
        assert.equal(custom(doc)[0].name,'');
        assert.equal(custom(doc)[0].propertyId,2);
        assert.equal(custom(doc)[1].typedValue.children.length,3);
        rejectEdit(doc,{kind,name:'',valueType:'lpwstr',value:'Invalid'});
        command(doc,{kind,name:'New property',valueType:'ui8',value:upper});
        assert.ok(custom(doc).at(-1).propertyId>3);
        for (const archiveMode of archiveModes) {
          const path=join(out,id+'-unnamed-'+foreign+'-'+archiveMode+'.pptx');
          const saved=writeCopy(doc,path,archiveMode,part);
          const result=readArchiveText(readOoxmlArchive(saved),part);
          assert.ok(result.includes('pid="2">'+fragment));
          const cold=open(path,saved);
          try {
            assert.deepEqual(custom(cold),custom(doc));
            if (!foreign) await schema(cold);
          } finally {cold.close()}
        }
      } finally {doc.close()}
    }
  });
  test('Property editing '+id,async()=>{
    const doc=open(input,raw);
    const evidence={build:buildId(),id,name,input:sha(raw),writes:[],changes:[],rejected:[]};
    const original=custom(doc);
    const sourceArchive=readOoxmlArchive(raw);
    const slide=doc.ast().presentation.slides[0];
    async function save(stage) {
      const active=custom(doc);
      agent(doc);
      for (const archiveMode of archiveModes) {
        const file=id+'-'+stage+'-'+archiveMode+'.pptx',path=join(out,file);
        const data=writeCopy(doc,path,archiveMode),archive=readOoxmlArchive(data);
        if (stage==='adjacent') assert.deepEqual(archive.get(part),sourceArchive.get(part));
        const cold=open(path,data);
        try {
          assert.equal(cold.ast().presentation.slides[0].hidden,!slide.hidden);
          assert.deepEqual(custom(cold),active);
          agent(cold);
          const reports=await schema(cold);
          evidence.writes.push({file,stage,sha256:sha(data),reports});
        } finally {cold.close()}
      }
    }
    try {
      evidence.initial=await schema(doc);
      for (const [valueType,value] of bad) {
        rejectEdit(doc,{kind,name:'Unsupported',valueType,value});
        evidence.rejected.push(valueType);
      }
      command(doc,{kind:'presentation.setSlideHidden',slideId:slide.id,hidden:!slide.hidden});
      await save('adjacent');
      for (let i=0;i<2;i++) {
        for (const operation of commands(i)) {
          if (i&&['empty','null'].includes(operation.valueType)) continue;
          command(doc,operation);
          evidence.changes.push({stage:i,name:operation.name,type:operation.valueType});
        }
        assert.deepEqual(custom(doc).slice(0,original.length),original);
        await save(i?'updated':'created');
      }
      for (const {name} of commands(1)) command(doc,{kind,name,remove:true});
      assert.deepEqual(custom(doc),original);
      await save('removed');
    } finally {doc.close()}
    writeFileSync(join(out,id+'.json'),JSON.stringify(evidence)+'\n');
  });
  test('Cross-field schema diagnostics '+id,async()=>{
    const source=readOoxmlArchive(readFileSync(join(out,id+'-updated-full.pptx')));
    const xml=readArchiveText(source,part);
    const errors=[];
    for (const [label,find,replace] of [
      ['vector size','baseType="variant" size="2"','baseType="variant" size="3"'],
      ['array span','baseType="variant" lBounds="0" uBounds="1"','baseType="variant" lBounds="0" uBounds="3"'],
      ['wrong base type','baseType="i1" size="2"','baseType="i2" size="2"'],
    ]) {
      const changed=xml.replace(find,replace);
      assert.notEqual(xml,changed);
      writeArchiveText(source,part,changed);
      for (const edition of editions) {
        const r=await validatePptxSchema(source,{part,edition});
        assert.equal(r.invalidParts,1,label);
        assert.ok(r.issues.some(i=>i.detail.includes('Property')&&i.xpath.includes('/@')));
        errors.push({label,edition,issues:r.issues});
      }
    }
    writeFileSync(join(out,id+'-diagnostics.json'),JSON.stringify(errors)+'\n');
  });
}

// Resolve the fields from the actual saved packages before producing probes.
test('bind custom properties to both schema editions', () => independent('plan'));
for (const id of Object.keys(sources)) {
  test('Typed property probes '+id,async()=>{
    const plan=JSON.parse(readFileSync(join(out,id+'-plan.json')));
    const source=readOoxmlArchive(readFileSync(join(out,id+'-updated-full.pptx')));
    const checks=[];
    for (const {xml,...probe} of plan.probes) {
      assert.equal(sha(xml),probe.sha256);
      writeArchiveText(source,part,xml);
      const reports=[];
      for (const edition of editions) {
        try {
          const result=await validatePptxSchema(source,{part,edition});
          reports.push({edition,valid:result.invalidParts===0,issues:result.issues.slice(0,2)});
        } catch(error) {
          if (!String(error).includes('Invalid OPC custom')) throw error;
          reports.push({edition,valid:false,refused:'Invalid OPC custom property'});
        }
      }
      checks.push({...probe,reports});
    }
    writeFileSync(join(out,id+'-probes.json'),JSON.stringify(checks)+'\n');
    for (const row of checks) for (const report of row.reports) {
      assert.equal(report.valid,row.valid,row.key+' '+row.case+' '+report.edition);
    }
  });
}
test('independent typed property package checks', () => independent('verify'));
