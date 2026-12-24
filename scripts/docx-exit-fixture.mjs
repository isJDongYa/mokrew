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
import {wrap} from './docx-field-engine-cases.mjs';

const rels='word/_rels/document.xml.rels';
export const remote='https://example.invalid/reference?q=1';
const address=String.raw`HYPERLINK \l "Reading" \o "Go to entry"`;
export function legacyExitFixture(xml,parts,flag='yes'){
  const calc=flag==='yes'?'<w:calcOnExit/>':flag==='no'?'<w:calcOnExit w:val="false"/>':'';
  const data='<w:ffData><w:name w:val="Reading"/><w:enabled/>'+calc+
    '<w:entryMacro w:val="OnEntry"/><w:exitMacro w:val="OnExit"/>'+
    '<w:textInput><w:type w:val="number"/><w:default w:val="3"/><w:maxLength w:val="3"/></w:textInput></w:ffData>';
  const text=wrap('FORMTEXT','3',{data}).replace('<w:p>','<w:p><w:bookmarkStart w:id="911" w:name="Reading"/>')
    .replace('</w:p>','<w:bookmarkEnd w:id="911"/></w:p>');
  const rows=[text,wrap('= Reading + 10','13',{style:'simple'}),wrap('REF Reading','3'),wrap('= 8 * 7','held'),
    wrap('= 2 + 2','locked',{lock:true}),wrap(address,'Entry'),
    '<w:p><w:hyperlink r:id="rIdExit" w:history="true" w:tooltip="Open register"><w:r><w:t>External</w:t></w:r></w:hyperlink></w:p>',
    '<w:p><w:hyperlink w:anchor="Reading" w:history="0" w:tooltip="View field"><w:r><w:t>Internal</w:t></w:r></w:hyperlink></w:p>'];
  parts[rels]=strToU8(strFromU8(parts[rels]).replace('</Relationships>',
    '<Relationship Id="rIdExit" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="'+remote+'" TargetMode="External"/></Relationships>'));
  return xml.replace('<w:body>','<w:body>'+rows.join(''));
}
