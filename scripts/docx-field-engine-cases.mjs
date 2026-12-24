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
import {strFromU8,strToU8} from 'fflate';
const esc=v=>v.replaceAll('&','&amp;').replaceAll('"','&quot;');
export const wrap=(op,result,{style='complex',data='',lock=false}={})=>{
  const lockTag=lock?' w:fldLock="1"':'';
  const cache=result?'<w:r><w:t>'+result+'</w:t></w:r>':'';
  if(style==='simple')return '<w:p><w:fldSimple w:instr="'+esc(op)+'"'+lockTag+'>'+cache+'</w:fldSimple></w:p>';
  return '<w:p><w:r><w:fldChar w:fldCharType="begin"'+lockTag+'>'+data+'</w:fldChar></w:r><w:r><w:instrText xml:space="preserve"> '+esc(op)+' </w:instrText></w:r>'+
    '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'+cache+'<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>';
};
export const installFields=(rows,xml,parts,custom=()=>{})=>{
  // Explicit percent is absent from the original D092 zoom settings.
  const settings='word/settings.xml';
  parts[settings]=strToU8(strFromU8(parts[settings]).replace('<w:zoom ','<w:zoom w:percent="100" '));
  custom(parts);
  return xml.replace(/<w:body>[\s\S]*?<\/w:body>/u,()=>'<w:body>'+rows.join('')+'</w:body>');
};

export function statisticsRows(style){
  return [
    '<w:p><w:r><w:t xml:space="preserve">A&#x301; 北海&#xa0; </w:t></w:r>'+
    '<w:r><w:rPr><w:vanish/></w:rPr><w:t>Hidden</w:t></w:r>'+
    '<w:ins w:id="1" w:author="QA"><w:r><w:t>Blue</w:t></w:r></w:ins>'+
    '<w:del w:id="2" w:author="QA"><w:r><w:delText xml:space="preserve"> Lost</w:delText></w:r></w:del></w:p>',
    '<w:p><w:r><w:t> </w:t></w:r></w:p>',
    ...['NUMWORDS','NUMCHARS'].flatMap(code=>[wrap(code,'0',{style}),wrap(code,'777',{style,lock:true})]),
    wrap('XE "Hidden:Nested"','Index marker',{style}),
  ];
}

export function advanceRows(style){
  const r=value=>'<w:r><w:t>'+value+'</w:t></w:r>';
  const shift=wrap('ADVANCE \\r 8 \\u 3','OLD',{style}).slice(5,-6);
  const br='<w:r><w:br/></w:r>';
  return ['<w:p>'+r('origin')+shift+r('offset')+br+r('returned')+'</w:p>',
    '<w:p>'+r('origin')+r('control')+br+r('baseline')+'</w:p>',
    wrap('ADVANCE \\d 7','HELD',{style,lock:true}),wrap('ADVANCE \\r bad','UNCHANGED',{style}),
    wrap('= 2 + 3','0',{style})];
}
