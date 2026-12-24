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
const p=(n,text)=>'<w:p w14:paraId="54B0000'+n+'">'+text+'</w:p>';
const run=text=>'<w:r><w:t xml:space="preserve">'+text+'</w:t></w:r>';
const grant=(n,body)=>'<w:permStart w:id="'+n+'" w:edGrp="everyone"/>'+body+'<w:permEnd w:id="'+n+'"/>';
const field=n=>'<w:fldSimple w:instr=" = 7 + '+n+' ">'+run('OLD')+'</w:fldSimple>';

export const mainName='docx-54-editable-ranges.docx';
export const peerName='docx-22-relay-cabinet-stories.docx';
export const id=n=>'word:para:54B0000'+n;
export const protect={kind:'word.setDocumentProtection',protection:{edit:'readOnly',enforcement:true,formatting:false}};

export function permissionFixture(xml,peer=false){
  const body=p(1,run('Station flow '+(peer?'47':'19')+' sealed'))+
    p(2,run('Station ')+grant(1,run('flow '+(peer?'33':'28')))+run(' open'))+
    p(3,run('Reference ')+field(4))+
    p(4,run('Reading ')+grant(2,field(8)))+
    p(5,run('Do not change the witness line.'));
  return xml.replace(/<w:body>[\s\S]*?<\/w:body>/u,'<w:body>'+body+'<w:sectPr/></w:body>');
}
