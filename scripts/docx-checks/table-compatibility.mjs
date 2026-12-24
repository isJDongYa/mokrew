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
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
import {tableRoundTrip} from '../docx-table-roundtrip.mjs';
import {files,compatibilitySample,multi,priorities} from '../docx-table-compatibility.mjs';

const {next,trial,finish,table,word,root,main,report}=await tableRoundTrip('table-compatibility','HX-19',[
  ['D010',files[0],'61b42412d548'],
]);
report.flags=[];
for(const [name,flags,size,align,all] of [
  ['omitted',{},15,'center',false],
  ['explicit off',{override:'off',headers:'false'},15,'center',false],
  ['only style precedence',{override:'on',headers:'0'},11,'left',false],
  ['only header region',{override:'0',headers:'true',normal:12},15,'center',true],
  ['both',{override:'1',headers:'1'},11,'left',true],
  ['foreign setting',{override:'1',headers:'1',uri:'urn:other:compatibility'},15,'center',false],
  ['ordinary defaults',{normal:13,align:'right'},13,'right',false],
  ['size exception only',{normal:12,align:'right'},15,'right',false],
  ['alignment exception only',{normal:10},10,'center',false],
]){
  const parts=unzipSync(readFileSync(join(root,files[0])));
  parts[main]=strToU8(compatibilitySample(flags)(strFromU8(parts[main]),parts));
  const s=next('D010',zipSync(parts));
  const read=(doc,header)=>{
    const sheet=table(doc),rows=sheet.rows.slice(0,3);
    const cells=rows[1].cells.map(c=>{
      const {id}=c.blocks[0];
      const p=doc.read({scope:'paragraph',id,explainFormat:true}).word;
      return [p.runs[0].fontSize,p.paragraphFormat.alignment,p.runs[0].formatSources.fontSize,p.formatSources.alignment];
    });
    const base=[size,align,size===15?'table':'paragraphStyle',align==='center'?'table':'paragraphStyle'];
    assert.deepEqual(cells,[base,[12,'right','paragraphStyle','paragraphStyle'],[18,'right','direct','direct'],base]);
    assert.equal(rows[1].repeatHeader===true,header);
    const regions=rows.map(row=>row.cells[0].styleTrace.shadingSource);
    assert.deepEqual(regions,['firstRow',...(all&&header?['firstRow','band1Horz']:['band1Horz','band2Horz'])]);
    const switches=word(doc).settings.officeSettings;
    return {cells,regions,override:switches?.[priorities],headers:switches?.[multi]};
  };
  report.flags.push({name,flags,original:read(s,true)});
  const t=table(s);
  await trial(s,'D010',name,{kind:'word.setTableRowProperties',tableId:t.id,rowId:t.rows[1].id,properties:{repeatHeader:false}},
    doc=>read(doc,false),['HX-19','HX-22']);
  s.close();
}
await finish();
