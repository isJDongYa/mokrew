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
import {createHash} from 'node:crypto';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';

export const files=['docx-24-gantry-clearance-anchors.docx'];
export const owner='word:para:E0000010',landing='word:para:E0000011';
const ac='http://schemas.microsoft.com/office/drawing/2013/main/command';
const pc='http://schemas.microsoft.com/office/powerpoint/2013/main/command';
const ad='http://schemas.openxmlformats.org/drawingml/2006/main';
const doc='word/document.xml',heading='<wp:docPr id="2" name="Picture 2" descr="Blue survey marker"';
const definitions=['cxnSp','de','graphicFrame','grpSp','ink','pic','sp','tx'];
export const targets=definitions.map((name,i)=>({
  key:'OX-09'+i,list:name+'MkLst',leaf:(name==='de'?'pic':name)+'Mk'
}));
const start='<pc:docMk/>',slide='<pc:sldMk sldId="256" cId="1776"/>';
const master='<pc:sldMasterMk sldId="2147483648"/>',layout='<pc:sldLayoutMk sldId="2147483690"/>';
function sequences({list,leaf},i){
  const terminal=n=>leaf==='txMk' ? '<ac:txMk cp="'+n+'" len="6"><ac:context hash="1047" len="19"/></ac:txMk>'
    : '<ac:'+leaf+' id="'+n+'" creationId="{DEB543EE-67AB-44F6-9E5D-0787B74025A5}"/>';
  const last=terminal(2),alt=leaf==='txMk'?'<ac:spMk id="2"/>':last;
  const rows=[
    start+slide+last,
    slide+start+last,
    start+master+layout+alt,
    start+slide+terminal('4294967296'),
    start+master+terminal(8100+i),
    start+slide+'<z:'+leaf+' id="2"/>',
    last,
  ];
  return rows.map((body,j)=>'<a:ext uri="urn:proof:command:'+i+':'+j+'"><ac:'+list+'>'+body+'</ac:'+list+'></a:ext>').join('');
}
export function fixture(bytes){
  const parts=unzipSync(bytes);
  const ext='<a:extLst xmlns:a="'+ad+'" xmlns:pc="'+pc+'" xmlns:ac="'+ac+'" xmlns:z="urn:proof:other">'+
    targets.map(sequences).join('')+'<a:ext uri="urn:proof:unrelated"><z:picMkLst>'+start+slide+'<ac:picMk id="3"/></z:picMkLst></a:ext></a:extLst>';
  const xml=strFromU8(parts[doc]);assert.ok(xml.includes(heading+'/>'));
  parts[doc]=strToU8(xml.replace(heading+'/>',heading+'>'+ext+'</wp:docPr>'));
  return zipSync(parts);
}
export function checkTargets(groups){
  assert.equal(groups?.length,targets.length*7);
  return targets.map(({key,list,leaf},i)=>{
    const rows=groups.slice(i*7,i*7+7);
    assert.ok(rows.every(t=>t.kind===list && t.editable===false),key);
    const kinds=rows.map(t=>t.path.map(p=>p.kind));
    assert.deepEqual(kinds,[
      ['docMk','sldMk',leaf],['sldMk','docMk',leaf],
      ['docMk','sldMasterMk','sldLayoutMk',leaf==='txMk'?'spMk':leaf],
      ['docMk','sldMk',leaf],['docMk','sldMasterMk',leaf],
      ['docMk','sldMk',leaf],[leaf]
    ],key);
    const status=rows.map(t=>t.status);
    assert.deepEqual(status,['foreign-host','invalid-order','foreign-host',
      'invalid-identity','foreign-host','invalid-order','invalid-order'],key);
    assert.equal(rows[5].path.at(-1).role,'unknown');
    const k=leaf==='txMk'?'cp':'id';
    const ids=[0,3,4].map(n=>rows[n].path.at(-1)[k]);
    assert.deepEqual(ids,['2','4294967296',String(8100+i)]);
    assert.deepEqual(rows[0].path.map(p=>p.role),['presentation','presentation','drawing']);
    assert.equal(rows[0].path[1].sldId,'256');
    return {key,list,kinds,status,ids};
  });
}
export function ownerState(word){
  const rows=word.blocks.flatMap(p=>p.runs?.flatMap(r=>r.image?[{id:r.image.drawingId,paragraph:p.id,lists:r.image.retainedCommands}]:[])??[]);
  assert.deepEqual(rows.map(r=>r.id).sort(),['1','2','3','4','5']);
  assert.ok(rows.every(r=>r.id==='2'||r.lists===undefined));
  const owned=rows.find(r=>r.id==='2');
  return {paragraph:owned.paragraph,targets:checkTargets(owned.lists)};
}
export function inspect(bytes,initial){
  const lists=data=>strFromU8(unzipSync(data)[doc]).match(/<a:extLst xmlns:a="[^"]+" xmlns:pc=[\s\S]*?<\/a:extLst>/gu);
  const before=lists(initial),after=lists(bytes);
  assert.equal(before?.length,1);assert.deepEqual(after,before);
  const xml=strFromU8(unzipSync(bytes)[doc]);
  assert.ok(xml.includes(heading+'>'+after[0]+'</wp:docPr>'));
  return {extensions:createHash('sha256').update(after[0]).digest('hex'),count:targets.length*7};
}
