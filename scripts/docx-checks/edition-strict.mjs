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
// AU-02. Only the test process sees the altered schema. Leave installed files unchanged.
import assert from 'node:assert/strict';
import {spawnSync} from 'node:child_process';
import {realpathSync,mkdirSync,mkdtempSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {registerHooks} from 'node:module';
import {pathToFileURL} from 'node:url';
import {unzipSync,strFromU8} from 'fflate';
import {editionInputs,readSource,main,sha} from '../docx-edition-inputs.mjs';

const root=resolve(process.argv[2]),out=resolve(process.argv[3]),iso=resolve(process.argv[4]);
mkdirSync(out,{recursive:true});
const source=readSource(root),[base]=editionInputs(source);
assert.equal(base.name,'S-base.docx');
const body=unzipSync(base.bytes)[main];
const packageDir=packageFile('document');
const schemaDir='assets/ooxml-schemas',zip='OfficeOpenXML-XMLSchema-Strict.zip';
const ecma=join(packageDir,schemaDir);
const xmlNS='<xs:schema xmlns:xs="http://www.w3.org/2001/XMLSchema" targetNamespace="http://www.w3.org/XML/1998/namespace">'+
  '<xs:attribute name="space"><xs:simpleType><xs:restriction base="xs:NCName"><xs:enumeration value="default"/>'+
  '<xs:enumeration value="preserve"/></xs:restriction></xs:simpleType></xs:attribute></xs:schema>';
const xmlImport='<xsd:import namespace="http://www.w3.org/XML/1998/namespace"/>';
const nodes=['beforeAutospacing','afterAutospacing','nlCheck'];
const version=spawnSync('xmllint',['--version'],{encoding:'utf8'});
assert.equal(version.status,0,version.error?.message);
const report={tree:buildId(),source:sha(source),
  strictBase:{name:base.name,sha:base.sourceHash,part:sha(body)},xmlNS:sha(xmlNS),
  version:version.stderr.split('\n')[0].replace(/^.*using /u,''),samples:[]};
for(const [key,archive,sub] of [['ECMA',ecma,'off'],['ECMA-defaults-omitted',ecma,null],
    ['ECMA-defaults-false',ecma,'false'],['ISO-2026',iso,'0']]){
  const buffer=readFileSync(join(archive,zip)),defs=unzipSync(buffer);
  const stage=mkdtempSync(join(out,'schema-'));
  writeFileSync(join(stage,'xml.xsd'),xmlNS);
  writeFileSync(join(stage,'base.xml'),body);
  const sample={key,archive:sha(buffer),wml:sha(defs['wml.xsd']),defaults:[]};
  if(key==='ISO-2026')assert.equal(sample.archive,'5eb6200de11595c3e9c75d40261773475342ca368286af380a60914eb2e724b0');
  for(const [name,bytes] of Object.entries(defs)){
    if(!/^[\w-]+\.xsd$/u.test(name))continue;
    let text=strFromU8(bytes).replace(xmlImport,xmlImport.replace('/>',' schemaLocation="xml.xsd"/>'));
    if(name==='wml.xsd'){
      text=text.replace(/(name="(beforeAutospacing|afterAutospacing|nlCheck)" type="s:ST_OnOff" use="optional") default="(off|0)"/gu,
        (_,prefix,attribute,actual,offset)=>{
          assert.equal(actual,archive===iso?'0':'off');
          sample.defaults.push({attribute,line:text.slice(0,offset).split('\n').length,actual,prepared:sub});
          return prefix+(sub===null?'':' default="'+sub+'"');
        });
      assert.deepEqual(sample.defaults.map(row=>row.attribute),nodes);
      sample.prepared=sha(text);
    }
    writeFileSync(join(stage,name),text);
  }
  const test=spawnSync('xmllint',['--nonet','--noout','--schema','wml.xsd','base.xml'],{cwd:stage,encoding:'utf8'});
  sample.status=test.status;sample.messages=test.stderr.trim().split('\n');
  if(key==='ECMA'){
    assert.notEqual(test.status,0);
    assert.match(test.stderr,/schema .*failed to compile/iu);
    for(const name of nodes)assert.ok(test.stderr.includes(name));
  }else{
    assert.equal(test.status,0,test.stderr);
    assert.match(test.stderr,/base.xml validates/u);
  }
  assert.equal(sha(readFileSync(join(archive,zip))),sample.archive);
  report.samples.push(sample);
}
// Load the real validator with only its Strict schema adjustment omitted
// inside this process. Keep installed module resolution, assets and imports.
const path='dist/opc/ooxml/schemaValidation.js';
const validatorUrl=pathToFileURL(realpathSync(join(packageDir,path))).href;
const validator=readFileSync(join(packageDir,path),'utf8');
const staged=validator.replace(/xml = xml\.replaceAll\('type="s:ST_OnOff" [^\n]+/u,'');
assert.notEqual(staged,validator);
let loaded = false;
const redirect=registerHooks({load(url,context,next){
  const module = next(url,context);
  if(url !== validatorUrl) return module;
  assert.equal(Buffer.from(module.source).toString(),validator);
  loaded = true;
  return {...module,source:staged};
}});
const {createDocxDocumentSession:open}=await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const s=open(base.name,base.bytes);
try{
  const ast=s.ast(),before=s.state();
  await assert.rejects(s.validateSchema(undefined,main),err=>{
    assert.ok(loaded, 'Installed validator was not loaded');
    assert.equal(err.code,'docx-schema-compiler');
    assert.equal(err.category,'schema-compiler');assert.equal(err.family,'strict');
    assert.equal(err.edition,'ECMA-376:2016');assert.ok(err.cause);
    const messages=err.cause.details?.map(d=>d.message.trim())??[];
    for(const node of nodes)assert.ok(messages.some(m=>m.includes(node)),JSON.stringify(messages));
    report.wasm={validator:sha(validator),copy:sha(staged),message:err.message,code:err.code,category:err.category,
      family:err.family,edition:err.edition,messages};
    return true;
  });
  assert.strictEqual(s.ast(),ast);assert.deepEqual(s.state(),before);
  assert.equal(sha(readFileSync(join(packageDir,path))),sha(validator));
  assert.equal(sha(readSource(root)),report.source);
}finally{s.close();redirect.deregister()}
writeFileSync(join(out,'strict.json'),JSON.stringify(report,null,2)+'\n');
console.log(report.samples.map(s=>[s.key,s.status]),report.wasm.code);
