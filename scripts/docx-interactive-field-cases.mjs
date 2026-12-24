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
import {unzipSync,zipSync,strToU8,strFromU8} from 'fflate';
import {installFields,wrap} from './docx-field-engine-cases.mjs';

export const interactiveFieldFixtures = ['docx-59-interactive-field-register.docx'];
export const routingAnswer = 'Week 26';
export const terminalDefault = 'Station 4';
export const autoTextName = 'Inspect central landing';
export const autoTextValue = 'Check the central landing.';

const glossary='word/glossary/document.xml';
const richEntry=xml=>xml.replace('<w:t>Check the central landing.</w:t>', '<w:rPr><w:b/><w:color w:val="234599"/></w:rPr><w:t xml:space="preserve">Check the </w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t>central landing.</w:t>');
export function sameName(bytes){
  const parts=unzipSync(bytes),xml=strFromU8(parts[glossary]);
  const changed=richEntry(xml).replace('Inspect central landing','Inspect lower platform')
    .replace(/(<w:docPartPr><w:name w:val="Inspect lower platform"\/><w:style w:val="Heading1"\/><w:category><w:name w:val=")Inspection instructions/u,'$1North')
    .replace('Inspection instructions','South');
  assert.notEqual(changed,xml);
  parts[glossary]=strToU8(changed);
  return Buffer.from(zipSync(parts,{mtime:new Date('2026-12-01T00:00:00Z')}));
}

export function glossaryFields(bytes) {
  const parts=unzipSync(bytes),main='word/document.xml';
  const rows=['simple','complex'].flatMap(style=>[
    wrap('AUTOTEXT "'+autoTextName+'"','OLD',{style}),
    wrap('AUTOTEXT Name','OLD',{style}),
    wrap('AUTOTEXT "'+autoTextName+'"','Locked',{style,lock:true}),
  ]);
  parts[glossary]=strToU8(richEntry(strFromU8(parts[glossary])));
  parts[main]=strToU8(strFromU8(parts[main]).replace('<w:body>','<w:body>'+rows.join('')));
  return Buffer.from(zipSync(parts,{mtime:new Date('2026-12-01T00:00:00Z')}));
}

export function formFields(bytes,protection='') {
  const parts=unzipSync(bytes),main='word/document.xml',settings='word/settings.xml';
  const form=(title,type,properties,enabled=true)=>'<w:ffData><w:name w:val="'+title+'"/><w:enabled w:val="'+Number(enabled)+'"/><w:'+type+'>'+properties+'</w:'+type+'></w:ffData>';
  const check='<w:sizeAuto/><w:default w:val="1"/>';
  const list='<w:result w:val="1"/><w:default w:val="0"/><w:listEntry w:val="North"/><w:listEntry w:val="West"/>';
  const number='<w:type w:val="number"/><w:default w:val="42"/><w:maxLength w:val="3"/>';
  const rows=[
    wrap('FORMCHECKBOX','☒',{data:form('Review','checkBox',check)}),
    wrap('FORMDROPDOWN','South',{data:form('Port','ddList',list)}),
    wrap('FORMTEXT','42',{data:form('Count','textInput',number)}),
    wrap('FORMCHECKBOX','☒',{data:form('Inactive','checkBox',check,false)}),
    wrap('FORMTEXT','45',{data:form('Locked','textInput',number),lock:true}),
    wrap('REF Missing','Cached'),
  ];
  parts[main]=strToU8(installFields(rows,strFromU8(parts[main]),parts));
  if(protection)parts[settings]=strToU8(strFromU8(parts[settings]).replace('<w:defaultTabStop',
    '<w:documentProtection w:edit="'+protection+'" w:enforcement="1"/><w:defaultTabStop'));
  return Buffer.from(zipSync(parts,{mtime:new Date('2026-12-01T00:00:00Z')}));
}

export function customMergeFields(bytes) {
  const parts=unzipSync(bytes),main='word/document.xml';
  const rows=[wrap('MERGEFIELD "站点"','«站点»',{style:'simple'}),
    wrap('MERGEFIELD "站点" \\m','«站点»'),wrap('MERGEFIELD "编号"','«编号»'),
    wrap('GREETINGLINE \\e "原称谓" \\l 2052','Greeting'),wrap('GREETINGLINE','Locked',{lock:true}),
    wrap('ADDRESSBLOCK','Address')];
  parts[main]=strToU8(installFields(rows,strFromU8(parts[main]),parts));
  return Buffer.from(zipSync(parts,{mtime:new Date('2026-12-01T00:00:00Z')}));
}
