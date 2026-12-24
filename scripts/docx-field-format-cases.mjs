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
import {strFromU8, strToU8, unzipSync, zipSync} from 'fflate';

export const formatFixtures=['docx-40-field-register.docx'];
export const clock={kind:'word.refreshFields',report:true,locale:'en-US',timeZone:'Asia/Shanghai',now:'2026-12-31T23:59:59Z'};
// Every expected result is literal, independent of the production formatter.
export const formats=[
  ['Grouping','= 1234.565 \\# "#,##0.00"','1,234.57'],
  ['Negative','= -45.675 \\# "0.00;(0.00);\'zero\'"','(45.68)'],
  ['Zero','= 0 \\# "0.00;(0.00);\'zero\'"','zero'],
  ['Prefix','= 2.3 \\# "\'USD \'000.00#"','USD 002.30'],
  ['Escaped','= 12 \\# "000\\#"','012#'],
  ['Roman upper','= 49 \\* ROMAN','XLIX'],
  ['Roman lower','= 49 \\* roman','xlix'],
  ['Alphabetic','= 28 \\* ALPHABETIC','AB'],
  ['Chinese','= 10103 \\* DBNUM1','一万零一百零三'],
  ['Money','= 123.45 \\* DBNUM2','壹佰贰拾叁元肆角伍分'],
  ['Upper','QUOTE "draft 3" \\* Upper','DRAFT 3'],
  ['Lower','QUOTE "FINAL" \\* Lower','final'],
  ['Words','QUOTE "blue sky" \\* Caps','Blue Sky'],
  ['First','QUOTE "blue sky" \\* FirstCap','Blue sky'],
  ['System date','DATE \\@ "yyyy-MM-dd HH:mm:ss"','2027-01-01 07:59:59'],
  ['Document date','CREATEDATE \\@ "yyyy-MM-dd \'at\' HH:mm"','2026-04-19 at 09:30'],
  ['Quoted date','SAVEDATE \\@ "yyyy \'O\'\'clock\' MM-dd"','2026 O\'clock 11-28'],
  ['Escaped date','TIME \\@ "HH:mm \\m"','07:59 m'],
  ['Style from result','QUOTE "retain" \\* MERGEFORMAT','retain'],
  ['Style from code','QUOTE "inherit" \\* CHARFORMAT','inherit'],
  ['Unsupported','= 23 \\* UnknownNumeral','OLD'],
];
const xml=value=>value.replaceAll('&','&amp;').replaceAll('"','&quot;').replaceAll('<','&lt;').replaceAll('>','&gt;');
export function fieldFormatCopy(source,complex) {
  const parts=unzipSync(source);
  const body=formats.map(([label,instruction])=>{
    const result='<w:r><w:rPr><w:b/><w:color w:val="175C91"/></w:rPr><w:t>OLD</w:t></w:r>';
    const field=complex ? '<w:r><w:fldChar w:fldCharType="begin" w:dirty="true"/></w:r>'+
      '<w:r><w:rPr><w:i/><w:color w:val="9B3253"/></w:rPr><w:instrText xml:space="preserve"> '+xml(instruction)+' </w:instrText></w:r>'+
      '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'+result+'<w:r><w:fldChar w:fldCharType="end"/></w:r>'
      : '<w:fldSimple w:instr="'+xml(instruction)+'" w:dirty="1">'+result+'</w:fldSimple>';
    return '<w:p><w:pPr><w:spacing w:after="60" w:line="300" w:lineRule="exact"/></w:pPr>'+
      '<w:r><w:t xml:space="preserve">'+label+'    </w:t></w:r>'+field+'</w:p>';
  }).join('');
  parts['word/document.xml']=strToU8(strFromU8(parts['word/document.xml']).replace(/<w:body>[\s\S]*?<\/w:body>/u,()=>'<w:body>'+body+'</w:body>'));
  const settings=strFromU8(parts['word/settings.xml']);
  const vars=settings.match(/<w:docVars>[\s\S]*?<\/w:docVars>/u)[0];
  parts['word/settings.xml']=strToU8(settings.replace(vars,'').replace('<w:rsids>',vars+'<w:rsids>').replace('<w:zoom ','<w:zoom w:percent="100" '));
  return Buffer.from(zipSync(parts,{mtime:new Date('2026-12-01T00:00:00Z')}));
}
