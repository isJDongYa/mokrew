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
export const captionNoteFixtures = ['docx-52-caption-note-register.docx'];
export const pictureCaption = 'Figure 4 — Control console close-up';
export const chartCaption = 'Figure 5 — Inspection pressure chart';
export const noteText = 'Quality assurance excerpt. Field review source';
export const noteLink = 'https://example.org/inspection-note';

// Replace only the body of the isolated register copy, keeping its styles and section.
export function captionChapters(bytes,complex=false) {
  const parts=unzipSync(bytes),main='word/document.xml';
  const p=(id,text,h=false)=>'<w:p w14:paraId="B000000'+id+'">'+(h?
    '<w:pPr><w:pStyle w:val="Heading1"/><w:outlineLvl w:val="0"/></w:pPr>':'')+
    '<w:r><w:t>'+text+'</w:t></w:r></w:p>';
  const sequence='<w:p w14:paraId="B0000009"><w:pPr><w:pStyle w:val="Caption"/></w:pPr>'+
    '<w:r><w:t>图 </w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r>'+
    '<w:r><w:instrText> SEQ 图 \\s 1 \\* ARABIC </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>'+
    '<w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r><w:r><w:t> — 旧图</w:t></w:r></w:p>';
  const body=[p(1,'第一章',true),p(2,'新增图位置'),p(3,'首图位置'),p(4,'次图位置'),
    p(5,'第二章',true),p(6,'第三图位置'),complex?sequence:'',p(7,'图号引用位置'),p(8,'完整引用位置'),
    p('A','标签和编号位置'),p('B','说明位置'),p('C','页码位置')].join('');
  parts[main]=strToU8(strFromU8(parts[main]).replace(/<w:body>[\s\S]*?(?=<w:sectPr)/u,'<w:body>'+body));
  return zipSync(parts);
}
