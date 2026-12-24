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
import { createRequire } from 'node:module';
import { pathToFileURL } from 'node:url';
import { buildId, installed, packageFile } from './document-check.mjs';
// Read the original declaration lines, including whitespace, from the same
// four archives used to build the product's validation profiles.
import assert from 'node:assert/strict';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {resolve,join} from 'node:path';
import {strFromU8,unzipSync} from 'fflate';
import {SaxesParser} from 'saxes';
import {sha} from './docx-edition-inputs.mjs';
const { ooxmlSchemaProfile } = await installed('document/dist/opc/ooxml/schemaValidation.js');

// The schema resolver is registered in the installed document module's
// WASM instance. A second copy cannot resolve the imports in a wrapper XSD.
const resolveDependency = createRequire(packageFile('document/package.json')).resolve;
export const { ParseOption, XmlDocument, XmlLibError, XsdValidator } = await import(pathToFileURL(resolveDependency('libxml2-wasm')));

const expected={
  ES:'73fab4b04ddd93da020ed07583f755466dcaf69f115b2ff6649af7ae16a816f7',
  ET:'d34187520749998af306faf1b730e568b0ca6d88ad24638a407c0a9bb4ca04fc',
  IS:'5eb6200de11595c3e9c75d40261773475342ca368286af380a60914eb2e724b0',
  IT:'734d2acb903c1a4b625dbce8c22ef8e8fc329c16cd9e6dde8cb79a9ccbd484f2'
};
function schema(bytes){
  const parser=new SaxesParser({xmlns:true}),stack=[],nodes=[];
  parser.on('opentagstart',tag=>{
    const node={kind:tag.name.split(":").at(-1),line:parser.line,children:[],attr:{}};
    stack.at(-1)?.children.push(node);
    stack.push(node);
    nodes.push(node);
  });
  parser.on('opentag',tag=>{
    assert.equal(tag.uri,'http://www.w3.org/2001/XMLSchema');
    for(const a of Object.values(tag.attributes))stack.at(-1).attr[a.name]=a.value;
  });
  parser.on('closetag',()=>stack.pop());
  parser.write(strFromU8(bytes)).close();
  const root=nodes[0],named=new Map();
  for(const item of root.children)if(item.attr.name)named.set(item.kind+':'+item.attr.name,item);
  return {root,nodes,named,namespace:root.attr.targetNamespace};
}
export function* catalogs(isoFolder){
  for(const code of Object.keys(expected)){
    const label=code[1]==='S'?'Strict':'Transitional',family=label.toLowerCase();
    const src=code[0]==='I'?resolve(isoFolder):packageFile('document/assets/ooxml-schemas');
    const bytes=readFileSync(join(src,'OfficeOpenXML-XMLSchema-'+label+'.zip'));
    assert.equal(sha(bytes),expected[code],code);
    const iso2026=code[0]==='I'?bytes:undefined,profile=ooxmlSchemaProfile(family,iso2026);
    const files=unzipSync(bytes),cache=new Map();
    function read(name){
      if(!cache.has(name)){
        const doc=schema(files[name]);
        assert.ok(profile.paths.get(doc.namespace)?.endsWith('/'+name),name);
        cache.set(name,doc);
      }
      return cache.get(name);
    }
    yield {family,code,iso2026,profile,read};
  }
}
export function saveReport(out,name,rows){
  mkdirSync(out,{recursive:true});
  const tree=buildId();
  writeFileSync(join(out,name+'.json'),JSON.stringify({tree,archives:expected,rows},null,2)+'\n');
  for(const code of Object.keys(expected))console.log(name,code,rows.filter(r=>r.code===code).length);
}
