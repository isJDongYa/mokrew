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
import test from 'node:test';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {arch,platform,release} from 'node:os';
import {buildId} from '../document-check.mjs';
import {out,sample,sha,parse,read,save,setup} from './support/runtime.mjs';
import {desktopOutputs} from './support/desktop-outputs.mjs';
import {raster} from './support/raster.mjs';

const cases=[
  {
    name:'field',fixture:'pdf-core-mokrew-k155-cid-widgets-20261214-8caf.pdf',
    scenario:'pdfCoreFields',file:'cid-desktop.pdf',value:'中e\u0301',
    query:{scope:'fields'}, select:result=>result.items.find(f=>f.name==='contact.city').value,
    change:(_,value)=>({operation:'setFormFieldValue',fieldName:'contact.city',value}),
  },
  {
    name:'table',fixture:'pdf-core-mokrew-k113-ledger-20261214-d2c1.pdf',
    scenario:'pdfCoreTables',file:'table-desktop.pdf',value:'123456789012',
    query:{scope:'tables',page:1,tableColumn:3},select:result=>result.items[1].text,
    change:({documentId,revision,items},text)=>({
      operation:'replaceTableCellText',pageNumber:1,documentId,revision,
      tableId:items[1].table,tableRow:items[1].rowIndex,tableColumn:items[1].columnIndex,
      text,confirmInferred:true,
    }),
  },
];

for(const {name,fixture,scenario,file,query,select,value,change} of cases){
  test('PDF-K-220 desktop and Agent preserve the same '+name+' in the saved file',()=>setup(async({open,send,tool})=>{
    const desktop=readFileSync(join(desktopOutputs(scenario),file));
    const source=sample(fixture), original=parse(source);
    const {id,path}=await open(fixture);
    const {content,document}=await tool('document_read',{id,pdf:query});
    const before=select(content);
    assert.equal(before,select(read(original,query)));
    assert.notEqual(before,value);
    await tool('document_edit',{id,revision:document.revision,edit:change(content,value)});
    assert.deepEqual(readFileSync(path),source);
    await send('document.save',{id});
    await send('document.discard',{id});
    const agent=readFileSync(path);
    writeFileSync(join(out,name+'-agent.pdf'),agent);

    const inspect=async bytes=>{
      assert.ok(bytes.subarray(0,source.length).equals(source));
      const tree=parse(bytes);
      assert.equal(select(read(tree,query)),value);
      assert.equal(tree.pages.length,original.pages.length);
      assert.equal(tree.model.objectReferences.unresolved.length,0);
      const pixels=[];
      for(let page=1;page<=tree.pages.length;page++) pixels.push(sha(await raster(fixture,tree,page,1)));
      return {digest:sha(bytes),value,pages:tree.pages.length,revisions:tree.model.xref.revisions.length,pixels};
    };
    const fromAgent=await inspect(agent), fromDesktop=await inspect(desktop);
    save(name,{build:buildId(),platform:platform(),arch:arch(),release:release(),node:process.version,
      locale:Intl.DateTimeFormat().resolvedOptions().locale,fixture,source:sha(source),before,scenario,file,
      fromAgent,fromDesktop,renderer:'Node canvas at 72 dpi for both saved files'});
    assert.deepEqual(fromAgent,fromDesktop);
    assert.deepEqual(agent,desktop);
  }));
}
