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
import { buildId, installed, packageFile } from '../document-check.mjs';
// EX-03 and IS-03. Validate the same logical XML bytes twice for each grammar,
// once as written and once with markup compatibility preprocessing.
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {ParseOption,XmlDocument,XmlLibError,XsdValidator} from '../docx-declarations.mjs';
const { readOoxmlArchive } = await installed('document/dist/opc/opc/package.js');
const { ooxmlSchemaProfile,validateOoxmlSchema,readOoxmlSchemaDefinition } = await installed('document/dist/opc/ooxml/schemaValidation.js');
import {samples,sha} from '../docx-extension-records.mjs';

const [,,root,manifest,instances,compiled,iso,output]=process.argv;
assert.ok(root&&manifest&&instances&&compiled&&iso&&output,'Expected test1, manifest, part diagnostics, corpus folder, ISO catalog and new JSON path');

const source=readFileSync(instances);
assert.equal(sha(source),'bf025f49fcf9b3d93b43ef96df82f7600c7adfc1359f18198422e6a842b1d868');
const baseline=JSON.parse(source);
const inventory=JSON.parse(readFileSync(join(compiled,'inventory.json')));
assert.equal(inventory.tree,buildId());
assert.deepEqual(inventory.failures,[]);
assert.equal(inventory.rows.length,150);
const report={tree:buildId(),source:sha(source),archives:{},checks:[],changed:[],separate:[],deltas:[],version:[],legacy:[]};
const stages=['source','incremental','full'];
const grammars=new Map(),cache=new Map();
for(const [family,label] of [['strict','Strict'],['transitional','Transitional']]){
  for(const edition of ['E','I']){
    const dir=edition==='I'?iso:packageFile('document/assets/ooxml-schemas');
    const archive=readFileSync(join(dir,'OfficeOpenXML-XMLSchema-'+label+'.zip'));
    const key=edition+label[0];
    assert.equal(sha(archive),baseline.schemaSHA256[key]);
    report.archives[key]=sha(archive);
    const iso2026=edition==='I'?archive:undefined;
    grammars.set(key,{family,iso2026,profile:ooxmlSchemaProfile(family,iso2026)});
  }
}
// When WML references a VML shape the product loads VML declarations too.
// Recompile WML alone from the same resolver to reproduce the historic grammar
// boundary. Keep the product result, including VML diagnostics, separately.
const standalone=new Map(),option=ParseOption.XML_PARSE_NONET|ParseOption.XML_PARSE_NO_XXE;
function standaloneGrammar(url){
  if(standalone.has(url))return standalone.get(url);
  const source=XmlDocument.fromString(readOoxmlSchemaDefinition(url),{url,option});
  try{
    const validator=XsdValidator.fromDoc(source);
    standalone.set(url,validator);
    return validator;
  }finally{source.dispose()}
}
function diagnostics(validator,xml){
  try{validator.validate(xml);return []}
  catch(error){
    assert.ok(error instanceof XmlLibError&&error.details.length,error);
    return error.details;
  }
}
function validate(bytes,member,key){
  const hash=sha(bytes),id=key+hash;
  if(cache.has(id))return cache.get(id);
  const {family,iso2026,profile}=grammars.get(key);
  const {part:path,contentType,root}=member;
  let projection;
  const projected=validateOoxmlSchema(new Map([[path,bytes]]),[{path,contentType}],family,undefined,
    {iso2026,validateProjection:(_,xml)=>{projection=xml}});
  assert.equal(projected.checkedParts,1,path);
  assert.equal(projected.skippedParts,0,path);
  const url=profile.paths.get(root[0]),validator=profile.validators.get(url);
  assert.ok(validator,path);
  const result={hash,schema:url.split('/').pop(),raw:0,projected:projected.issueCount,
    findings:projected.issues.slice(0,3).map(({detail,xpath})=>[xpath,detail])};
  const xml=XmlDocument.fromBuffer(bytes,{url:path,option});
  try{
    const details=diagnostics(validator,xml);
    result.raw=details.length;
    result.examples=details.slice(0,3).map(({xpath,message})=>[xpath,message.trim()]);
    if(result.schema==='wml.xsd'&&family==='transitional'){
      const separate=standaloneGrammar(url);
      const filtered=XmlDocument.fromString(projection,{url:path,option});
      try{
        result.alone={raw:diagnostics(separate,xml).length,projected:diagnostics(separate,filtered).length};
      }finally{filtered.dispose()}
    }else result.alone={raw:result.raw,projected:result.projected};
  }finally{xml.dispose()}
  cache.set(id,result);
  return result;
}
function inspect(sample){
  const {id,main,hash}=sample;
  const file=inventory.rows.find(x=>x.id===id),old=baseline.instances.find(x=>x.id===id);
  assert.equal(file.hash,hash);
  assert.equal(file.main,main);
  const packages={source:readOoxmlArchive(sample.read())};
  for(const stage of sample.blocked?[]:stages.slice(1)){
    const {filename,digest}=file.modes[stage];
    assert.equal(filename,id+'-'+stage+'.docx');
    const saved=readFileSync(join(compiled,filename));
    assert.equal(sha(saved),digest);
    packages[stage]=readOoxmlArchive(saved);
  }
  for(const [part,previous] of Object.entries(old.parts)){
    if(!Object.hasOwn(previous,'E'))continue;
    const member=file.parts.find(r=>r.part===part);
    assert.ok(member,id+' '+part);
    assert.equal(sha(packages.source.get(part)),member.digest);
    assert.equal(member.root[1],previous.root);
    const entry={id,part};
    const {profile}=previous;
    assert.equal(profile,sample.family==='strict'?'ES':'ET');
    for(const [stage,records] of Object.entries(packages)){
      const bytes=records.get(part);
      const E=validate(bytes,member,profile),I=validate(bytes,member,'I'+profile[1]);
      assert.equal(E.schema,previous.model+'.xsd');
      assert.equal(E.schema,I.schema);
      entry[stage]={E,I};
      if(stage==='source'){
        for(const [mode,value] of [['raw',E.alone.raw],['E',E.alone.projected],['I',I.alone.projected]]){
          if(Boolean(previous[mode])!==Boolean(value))report.legacy.push({id,part,mode,from:previous[mode]?.[0]??0,to:value});
        }
        if(Boolean(E.projected)!==Boolean(I.projected))report.version.push([id,part,E.projected,I.projected]);
        continue;
      }
      for(const mode of ['E','I']){
        const {raw,projected}=entry[stage][mode],before=entry.source[mode];
        const standalone=entry[stage][mode].alone;
        if(Boolean(standalone.raw)!==Boolean(before.alone.raw))
          report.separate.push([id,part,stage,mode,before.alone.raw,standalone.raw]);
        assert.equal(Boolean(standalone.projected),Boolean(before.alone.projected),id+' projected standalone '+part);
        if(Boolean(raw)!==Boolean(before.raw))report.changed.push([id,part,stage,mode,before.raw,raw]);
        if(Boolean(projected)!==Boolean(before.projected))report.deltas.push([id,part,stage,mode,before.projected,projected]);
      }
      if(stage==='full')for(const which of ['E','I']){
        // Full mode reserializes XML. Verify the observed bytes against each
        // writer's own frozen inventory, then compare the diagnostics.
        const {hash:fullHash,...full}=entry.full[which];
        const {hash:incHash,...incremental}=entry.incremental[which];
        const digest=mode=>file.modes[mode].rewritten.find(([p])=>p===part)?.[1]??member.digest;
        assert.equal(fullHash,digest('full'));
        assert.equal(incHash,digest('incremental'));
        assert.deepEqual(full,incremental,id+' '+part+' independent writers');
      }
    }
    report.checks.push(entry);
  }
}
try{for(const sample of samples(root,manifest))inspect(sample)}
finally{for(const validator of standalone.values())validator.dispose()}
writeFileSync(output,JSON.stringify(report,null,2)+'\n',{flag:'wx'});
assert.equal(report.checks.length,1467);
assert.deepEqual(report.deltas,[]);
assert.deepEqual(report.legacy,[]);
for(const which of ['E','I']){
  const witnesses=report.checks.filter(r=>r.source[which].projected!==r.source[which].alone.projected);
  assert.deepEqual(witnesses.map(r=>r.id),['D109','D116','D126']);
  for(const witness of witnesses)for(const stage of stages){
    const result=witness[stage][which];
    assert.equal(result.alone.projected,0);
    assert.equal(result.projected,1);
    assert.match(result.findings[0][0],/\/v:shape\/v:imagedata$/u);
    assert.match(result.findings[0][1],/attribute 'title'/u);
  }
}
const oldChanges=['D050','D069','D104','D105','D106','D108','D117','D124','D126','D132','D133','D139','D142','D143','D148','D149','D150','D154'];
for(const [stage,key] of [['incremental','inc'],['full','full']]){
  const expected=baseline.instances.flatMap(f=>Object.entries(f[key]?.differentDiagnostics??{})
    .filter(([p,info])=>!f.parts[p].raw&&info.raw).map(([p])=>[f.id,p]));
  assert.deepEqual(expected.map(([id])=>id),oldChanges);
  for(const mode of ['E','I']){
    const changed=report.changed.filter(row=>row[2]===stage&&row[3]===mode);
    const historical=report.separate.filter(row=>row[2]===stage&&row[3]===mode);
    // D153 starts without an MCE declaration. The three unknown shapes
    // invalidate E at source but the I lax wildcard accepts all three.
    const reference=mode==='E'?expected:[...expected,['D153','word/document.xml']].sort(([a],[b])=>a.localeCompare(b));
    assert.deepEqual(historical.map(([id,p])=>[id,p]),reference);
    assert.ok(historical.every(([,,,,before,after])=>before===0&&after>0));
    assert.deepEqual(changed.map(([id,p])=>[id,p]),reference.filter(([id])=>id!=='D126'));
    assert.ok(changed.every(([,p,,,before,after])=>before===0&&after>0));
  }
}
assert.deepEqual(report.version.map(([id])=>id),['D136','D138','D145','D153']);
assert.ok(report.version.every(([,p,e,i])=>p==='word/document.xml'&&e>0&&i===0));
assert.equal(report.tree,buildId());
console.log('1467 XML parts, 18/19 new raw failures in standalone E/I grammars, 17/18 with product VML, no change in projected outcomes.');
