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
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
import assert from 'node:assert/strict';

export const groups=[
  {id:'WF-073',name:'AUTONUM',levels:[1,0,0,2,0,1,0],
    switches:['','',' \\s ":"','','',' \\* ROMAN',''],expected:['1.','1.','2:','1.','1.','II.','1.']},
  {id:'WF-074',name:'AUTONUMLGL',levels:[1,2,2,1,2],
    switches:['','',' \\e','',''],expected:['1.','1.1.','1.2','2.','2.1.'],moved:['1.','1.1.','2.','2.1.','2.2']},
  {id:'WF-075',name:'AUTONUMOUT',levels:[1,2,2,1,2],
    expected:['I.','A.','B.','II.','A.'],moved:['I.','A.','II.','A.','B.']},
  {id:'WF-077',name:'BIDIOUTLINE',levels:[1,2,2,1,2],
    expected:['1-','1-1-','1-2-','2-','2-1-'],moved:['1-','1-1-','2-','2-1-','2-2-']},
  {id:'WF-061',name:'SYMBOL',levels:[0,0,0,0,0,0],
    switches:[' 65',' 66 \\a',' 0x20ac \\u \\f "Arial" \\s 18',' 0x82A0 \\j',' 0x0260e \\u \\f "Missing Field Font 918" \\s 24 \\h',' 0xf041 \\f "Symbol"'],
    expected:['A','B','€','あ','☎','\uf041'],paint:['A','B','€','あ','☎','Α']},
];
export const main='word/document.xml';
export const filename='docx-51-heading-contents.docx';
export function fixture(bytes,selected=groups,representation='mixed'){
  const parts=unzipSync(bytes);
  parts[main]=strToU8(fieldDocument(strFromU8(parts[main]),selected,representation));
  return zipSync(parts);
}
export function fieldDocument(source,selected,representation){
  let number=0;
  const body=selected.flatMap(({levels,name,switches})=>levels.map((level,index)=>{
    const code=name+(switches?.[index]??''),safe=code.replaceAll('"','&quot;');
    const style=level?'<w:pStyle w:val="Heading'+level+'"/>':'';
    const rtl=name==='BIDIOUTLINE' && index%2===0;
    const label=(rtl?'عنوان':'Section')+' '+name+' #'+(index+1)+'!';
    const complex=representation==='complex'||representation==='mixed' && index%2===0;
    const field=complex?'<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>'+code+'</w:instrText></w:r>'+
      '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>OLD</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>'
      :'<w:fldSimple w:instr="'+safe+'"><w:r><w:t>OLD</w:t></w:r></w:fldSimple>';
    const pid=(0xE014CA00+number++).toString(16).toUpperCase();
    return '<w:p w14:paraId="'+pid+'"><w:pPr>'+style+(rtl?'<w:bidi/>':'')+'<w:spacing w:before="0" w:after="0"/></w:pPr>'+field+
      '<w:r><w:t xml:space="preserve"> '+label+'</w:t></w:r></w:p>';
  })).join('');
  assert.ok(source.includes('xmlns:w14='));
  const changed=source.replace(/<w:body>[\s\S]*?<w:sectPr\b/u,'<w:body>'+body+'<w:sectPr');
  assert.notEqual(changed,source);return changed;
}
export const values=w=>w.fields.map(f=>({instruction:f.instruction,mode:f.representation,cache:f.result,
  display:f.intrinsic,boundaries:f.boundaries?.map(b=>b.kind)??[]}));
export function verify(rows,expected,refreshed){
  assert.deepEqual(rows.map(v=>v.display?.text),expected);
  for (const item of rows) {
    const complex=item.mode==='complex';
    assert.equal(item.cache,refreshed?complex?'':item.display.text:'OLD',item.instruction);
    assert.deepEqual(item.boundaries,complex?refreshed?['begin','end']:['begin','separate','end']:[]);
  }
}
