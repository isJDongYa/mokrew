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
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { main, sha } from './docx-edition-inputs.mjs';
import { linkedFieldFixtures } from './docx-linked-field-cases.mjs';

export const [master,appendix]=linkedFieldFixtures;
export const relative='parts/'+appendix;
export const instruction='RD "'+relative+'" \\p';
export const result='Gate, 1, 41\nValve, 42';

export function change(bytes,before,after){
  const parts=unzipSync(bytes),xml=strFromU8(parts[main]);
  assert.ok(xml.includes(before),before);
  parts[main]=strToU8(xml.replace(before,after));
  return Buffer.from(zipSync(parts,{mtime:new Date(2020,0,1),level:6}));
}

const marker=code=>'<w:fldSimple w:instr="'+code.replaceAll('"','&quot;')+'"><w:r><w:rPr><w:vanish/></w:rPr><w:t/></w:r></w:fldSimple>';
export function indexPair(original,source,authorities=false){
  assert.equal(sha(original),'a41e96ae161dc0d0683fbb9c0cf8a96f17898d43f27dcbb9f5b0defa427cddb6');
  assert.equal(sha(source),'0a4fafbbbbe36322800d718ef2d18026a2811658d3e165cc92d1821d13d4512c');
  const tag=name=>marker(authorities?'TA \\c 1 \\l "'+name+'"':'XE "'+name+'"');
  const linked=change(original,'RD &quot;'+appendix+'&quot; \\f',instruction.replaceAll('"','&quot;'));
  const code=authorities?'TOA \\c 1':'INDEX';
  const target=change(linked,'<w:sdt>','<w:p>'+tag('Gate')+'</w:p><w:p><w:fldSimple w:instr="'+code+
    '" w:dirty="1"><w:r><w:t>OLD</w:t></w:r></w:fldSimple></w:p><w:sdt>');
  let donor=source;
  for(const [heading,key] of [['Harbour access checklist','Gate'],['Valve inspection checkpoints','Valve']]){
    const end=heading+'</w:t></w:r></w:p>';
    donor=change(donor,end,end+'<w:p>'+tag(key)+'</w:p>');
  }
  return {target,donor};
}
