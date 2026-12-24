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
// PT-11. Audit real package relationships, including inputs that the slide reader must reject.
import assert from 'node:assert/strict';
import { join, resolve } from 'node:path';
import { readFileSync, writeFileSync } from 'node:fs';
import { test } from 'node:test';
import { documentCheck, installed } from './document-check.mjs';
import { sha256 as sha } from './pptx-external-agent-roundtrip.mjs';
import { session } from './pptx-checks/support/deck.mjs';
import { designSamples } from './pptx-checks/support/design-samples.mjs';
import { archiveModes, applyWithHistory, writeCopy } from './pptx-checks/support/native-edits.mjs';
import { verifyParts } from './pptx-checks/support/verify-parts.mjs';

const suite = 'relationship-policies';
const { read, output:out, table, build:digest } = designSamples(suite);
assert.ok(process.argv[3], 'Pass the directory containing 源包与编译.json after the relationship TSV directory');
const index = join(resolve(process.argv[3]), '源包与编译.json');
const baseline = JSON.parse(readFileSync(index, 'utf8'));
const catalog = table('pptx-relationship-coverage.tsv');
const roles = table('pptx-relationship-native-witnesses.tsv');
const runtime = 'growth.document.pptx/dist/engine/pptxRuntime/';
const { createPptxDocumentSession } = await session();
const {pptxRelationshipRules}=await installed(runtime+'presentation/relationshipRules.js');
const {inspectPptxRelationshipRules}=await installed(runtime+'presentation/relationshipPolicy.js');
const {readOoxmlArchive,writeOoxmlArchive,writeArchiveText,readArchiveText}=await installed('document/dist/opc/opc/package.js');
const {parseOoxmlPackageModel}=await installed('document/dist/opc/ooxml/packageModel.js');
const {parseOoxmlXml,serializeOoxmlXml,childOoxmlElements,getOoxmlAttribute,setOoxmlAttribute,ooxmlName}=await installed('document/dist/opc/ooxml/xmlAst.js');
const write=(key,data)=>writeFileSync(join(out,key+'.json'),JSON.stringify(data));
function inspect(bytes) {
  const parts=readOoxmlArchive(bytes,{packIri:true});
  const model=parseOoxmlPackageModel(parts,{allowUnnamedCustomProperties:true,packIri:true});
  return inspectPptxRelationshipRules(parts,model);
}

test('PT-11 match 109 catalogued URIs and the HD Photo original layer, inventory the 254 ZIP inputs',()=>{
  assert.equal(baseline.records.length,254);
  const photo='http://schemas.microsoft.com/office/2007/relationships/hdphoto';
  assert.equal(Object.keys(baseline.relations).length,109);
  assert.deepEqual([...pptxRelationshipRules.keys()].sort(),[...Object.keys(baseline.relations),photo].sort());
  assert.deepEqual(pptxRelationshipRules.get(photo),{role:'hdphoto',owners:'sld sldLayout sldMaster notes notesMaster handoutMaster',
    targetRoot:'',media:'image/vnd.ms-photo',references:'imgLayer:embed',count:'0..n',mode:'Internal',use:'explicit'});
  const policies=catalog.map(({type,standard,profile,intendedMode})=>{
    const spec=pptxRelationshipRules.get(type);
    assert.equal(spec.mode,intendedMode,type);
    return {type,standard,profile,...spec};
  });
  const records=[];
  let links=0;
  const checked=[];
  for(const {id,name,hash} of baseline.records) {
    const file=read(name);
    assert.equal(sha(file),hash);
    const inventory=inspect(file);
    const rows=inventory.filter(row=>row.detail.type);
    const missing=inventory.filter(row=>!row.detail.type);
    for (const witness of roles.filter(w=>w.fixture===name)) {
      const row=rows.find(row=>row.key===witness.id && row.detail.part===witness.relationships);
      assert.ok(row,name+' '+witness.type);
      const d=row.detail;
      assert.equal(d.type,witness.type);
      assert.equal(d.mode,witness.expectedMode);
      assert.equal(d.target,witness.target);
      assert.equal(d.source,witness.owner);
      checked.push({id,name,role:witness.roleCheck,key:witness.id,detail:d});
      assert.equal(d.roleIssues,['compatibility-only','example'].includes(witness.roleCheck)?witness.roleCheck:undefined);
      if (d.relationshipUse!==witness.roleCheck) {
        assert.equal(witness.roleCheck,'implicit');
        assert.equal(d.relationshipUse,'explicit');
        assert.ok(d.referenceCount>0);
      }
    }
    records.push({id,name,hash,rows,missing});
    links+=rows.length;
  }
  assert.equal(checked.length,124);
  assert.equal(links,13868);
  write('inventory',{digest,policies,records,checked});
  console.log('sources',records.length,'links',links,'witnesses',checked.length);
});

test('PT-11 each registered source stays linked during edits and cold reopen',()=>{
  const trace=[];
  function compare(doc,witnesses) {
    const report=doc.inspectPackage({section:'relationship-rules'});
    const all=[...report.rows];
    for(let offset=report.pageSize;offset<report.total;offset+=report.pageSize) {
      all.push(...doc.inspectPackage({section:'relationship-rules',offset}).rows);
    }
    assert.equal(all.length,report.total);
    return witnesses.map(w=>{
      const row=all.find(item=>item.key===w.id && item.detail.part===w.relationships);
      assert.ok(row,w.fixture+' '+w.id);
      assert.equal(row.detail.type,w.type);
      assert.equal(row.detail.target,w.target);
      assert.equal(row.detail.mode,w.expectedMode);
      return row;
    });
  }
  const groups=Map.groupBy(roles,w=>w.fixture);
  for (const [name,references] of groups) {
    const bytes=read(name);
    const d=createPptxDocumentSession(name,bytes);
    try {
      const before=compare(d,references);
      const signed=d.inspectPackage({section:'signatures'}).signatureState==='present';
      const slide=d.ast().presentation.slides[0];
      const command={kind:'presentation.setSlideHidden',slideId:slide.id,hidden:!slide.hidden};
      if (!signed) {
        applyWithHistory(d,command);
        assert.deepEqual(compare(d,references),before);
      } else assert.throws(()=>d.apply(command),/signed|签名/iu);
      const outputs=[];
      const original=readOoxmlArchive(bytes);
      for(const archiveMode of archiveModes) {
        const file='owner-'+trace.length+'-'+archiveMode+'.pptx';
        const path=join(out,file);
        if (signed) writeFileSync(path,d.serialize({archiveMode}));
        const disk=signed ? readFileSync(path) : writeCopy(d,path,archiveMode,slide.partPath);
        if (signed) assert.deepEqual(disk,bytes);
        const packageParts=readOoxmlArchive(disk);
        for(const w of references) {
          assert.deepEqual(packageParts.get(w.relationships),original.get(w.relationships));
          if (w.actualMode==='Internal' && w.resolvedTarget!==slide.partPath)
            assert.deepEqual(packageParts.get(w.resolvedTarget),original.get(w.resolvedTarget));
        }
        const reopened=createPptxDocumentSession(name,disk);
        try {
          assert.deepEqual(compare(reopened,references),before);
          if (!signed) assert.equal(reopened.ast().presentation.slides[0].hidden,command.hidden);
        } finally { reopened.close(); }
        outputs.push({file,sha256:sha(disk),archiveMode});
      }
      trace.push({name,hash:sha(bytes),signed,slide:slide.partPath,outputs,references:references.length});
    } finally { d.close(); }
  }
  assert.equal(trace.length,27);
  write('owners',trace);
});

test('PT-11 adverse packages for every registered URI and applicable mode, reference, target, cardinality and source checks',()=>{
  const trace=[];
  const put=(node,name,value)=>setOoxmlAttribute(node,ooxmlName('',name,''),value);
  const ordinal=(value)=>String(value).padStart(3,'0');
  for(const [index,item] of catalog.entries()) {
    const w=roles.find(row=>row.type===item.type && row.actualMode==='Internal') ?? roles.find(row=>row.type===item.type);
    const bytes=read(w.fixture);
    const data=readOoxmlArchive(bytes);
    const source=inspect(bytes).find(row=>row.detail.part===w.relationships && row.key===w.id);
    const spec=source.detail;
    const negative=(kind,mutate,newId=w.id,part=w.relationships)=>{
      const changed=new Map(data);
      const doc=parseOoxmlXml(readArchiveText(changed,part),part);
      const root=childOoxmlElements(doc)[0];
      const original=childOoxmlElements(parseOoxmlXml(readArchiveText(data,w.relationships),w.relationships))[0];
      const originalNode=childOoxmlElements(original).find(node=>getOoxmlAttribute(node,undefined,'Id')===w.id);
      const node=childOoxmlElements(root).find(node=>getOoxmlAttribute(node,undefined,'Id')===w.id);
      mutate(root,node,originalNode);
      writeArchiveText(changed,part,serializeOoxmlXml(doc));
      const file=ordinal(index+1)+'-'+kind+'.pptx';
      writeFileSync(join(out,file),writeOoxmlArchive(changed));
      const saved=readFileSync(join(out,file));
      let inventory;
      try { inventory=inspect(saved); }
      catch(error) {
        const property=pptxRelationshipRules.get(w.type).role;
        assert.ok(['customProperties','extendedProperties','metadata/core-properties'].includes(property));
        assert.ok(['mode','cardinality'].includes(kind));
        assert.match(error.message,kind==='mode'?/^OPC (custom|extended|core) property relationship must be internal$/u
          :/^OPC package has multiple (custom|extended|core) property relationships$/u);
        trace.push({index:index+1,file,sha256:sha(saved),kind,part,key:newId,type:w.type,error:error.message});
        return;
      }
      const result=inventory.find(row=>row.detail.part===part && row.key===newId);
      assert.ok(result,file+' '+w.type);
      const actual=result.detail.roleIssues?.split(' ')??[];
      assert.ok(actual.includes(kind),file+' '+w.type+' '+actual.join('/'));
      trace.push({index:index+1,file,sha256:sha(saved),kind,part,key:newId,type:w.type,observed:actual});
    };
    const bad='rUnreferencedPolicyClaim';
    if (spec.allowedModes!=='Internal/External') negative('mode',(_,node)=>{
      const external=spec.mode==='Internal';
      put(node,'TargetMode',external?'External':'Internal');
      put(node,'Target',external?'https://example.invalid/do-not-fetch.bin':'/docProps/core.xml');
    });
    if (pptxRelationshipRules.get(w.type).use==='implicit' && spec.relationshipUse==='explicit')
      negative('missing-reference',(_,node)=>put(node,'Id',bad));
    else if (spec.relationshipUse==='explicit'||spec.relationshipUse==='diagram-data-reference')
      negative('reference',(_,node)=>put(node,'Id',bad),bad);
    if (spec.roleLimit==='1'||spec.roleLimit==='0..1') negative('cardinality',(root,_,duplicate)=>{
      put(duplicate,'Id',bad);
      root.children.push(duplicate);
    },bad);
    if (spec.allowedOwners!=='*') {
      const owner=spec.source==='/'?[...data.keys()].find(path=>path.endsWith('.rels')&&path!=='_rels/.rels'):'_rels/.rels';
      negative('owner',(root,_,duplicate)=>{
        put(duplicate,'Id',bad);
        duplicate.name=ooxmlName(root.name.prefix,'Relationship',root.name.namespaceUri);
        put(duplicate,'Target',spec.mode==='Internal'?'/'+w.resolvedTarget:'https://example.invalid/no-load');
        root.children.push(duplicate);
      },bad,owner);
    }
    if (spec.mode==='Internal' && spec.expectedRoot) negative('target-root',(_,node)=>{
      const target=[...data.keys()].find(path=>path.endsWith('.xml') && path!=='[Content_Types].xml' &&
        path!==w.resolvedTarget && childOoxmlElements(parseOoxmlXml(readArchiveText(data,path),path))[0].name.localName!==spec.expectedRoot);
      assert.ok(target,w.fixture);
      put(node,'Target','/'+target);
    });
    assert.ok(trace.some(row=>row.type===item.type),item.type);
  }
  assert.equal(trace.length,386);
  write('adverse',trace);
});

// Supply the six saved samples from the relationshipCoverage desktop scene
// for the independent ZIP and XML audit of both sets of persisted files.
if (process.argv[4]) test('PT-11 independently inspect sources, adverse packages, native and desktop saves', () => {
  const { fixtures } = documentCheck('pptx',suite);
  verifyParts('relationship-policy-parts', [fixtures,index,resolve(process.argv[2]),out,resolve(process.argv[4])], { schemas:false });
});
