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
import {join} from 'node:path';
import {readFileSync,writeFileSync} from 'node:fs';
import {unzipSync,strFromU8} from 'fflate';
import {homeTools} from './check-xlsx-home-tools-desktop.mjs';
import {make,replacements,resource,rels,sheet,id} from './xlsx-opaque-fixtures.mjs';

const name='local-foreign-cell.xlsx';
export const opaqueFixtures=[{name,create:path=>writeFileSync(path,make(replacements.rich),{flag:'wx'})}];
export async function checkOpaqueCell(ctx){
  const t=await homeTools(ctx,'opaque-local',name);
  const path=join(ctx.project,name), initial=readFileSync(path);
  const entry=await ctx.activeDocument();
  const edit=async(cell,value,requestId)=>ctx.host.runtime.dispatch('tool.invoke',{
    workspace:ctx.workspace.id,name:'document_edit',input:{
      id:entry,requestId,revision:(await t.status()).revision,command:{kind:'sheet.setCell',sheet:id,cell,value},
    },
  });
  const read=async cell=>{
    let reply=await ctx.host.runtime.dispatch('tool.invoke',{workspace:ctx.workspace.id,
      name:'document_read',input:{id:entry,xlsx:{scope:'cell',sheetId:id,cell}}});
    if(reply.detailResource)reply=JSON.parse(ctx.host.runtime.resources.bytes(reply.detailResource).toString("utf8"));
    assert.ok(reply.ok,reply.text);
    return (reply.value??JSON.parse(reply.text)).content.xlsx.cell;
  };
  const before=await t.status();
  assert.equal((await read('A1')).valueEditBlocked,'opaque-content');
  await assert.rejects(edit('A1',91,'opaque-agent-denied'),/无法安全改写/u);
  await t.select('A1');
  await ctx.call('Input.insertText',{text:'88'});
  await t.enter();
  await ctx.until(()=>ctx.evaluate('document.body.innerText.includes("无法安全改写")'),'restricted edit explained');
  await ctx.shot('opaque-value-protected');
  await t.esc();
  assert.equal((await t.status()).revision,before.revision);
  assert.equal((await t.status()).dirty,before.dirty);
  assert.equal((await read('A1')).value,'417');
  await t.prove('protected',{refused:true});
  await t.select('D4');
  await ctx.call('Input.insertText',{text:'1209'});
  await t.enter();
  const value=async cell=>(await read(cell))?.value??null;
  await t.roundtrip(null,1209,()=>value('D4'));
  const ok=await edit('E4',1210,'opaque-adjacent');
  assert.ok(ok.ok,ok.text);
  await t.roundtrip(null,1210,()=>value('E4'));
  await ctx.shot('opaque-adjacent');
  await t.prove('adjacent',{user:await value('D4'),agent:await value('E4')});
  assert.deepEqual(readFileSync(path),initial);
  await t.finish(model=>{
    const parts=unzipSync(readFileSync(path)),original=unzipSync(initial);
    assert.deepEqual(parts[resource],original[resource]);
    assert.deepEqual(parts[rels],original[rels]);
    assert.equal(strFromU8(parts[sheet]).split('unique-payload').length,2);
    const values=new Map(model.cells.map(c=>[c.reference,c]));
    assert.ok(values.get('A1').opaqueValue);
    assert.equal(values.get('D4').content.value,1209);
    assert.equal(values.get('E4').content.value,1210);
    return {preserved:true,user:1209,agent:1210};
  });
  await ctx.shot('opaque-reopened');
}
