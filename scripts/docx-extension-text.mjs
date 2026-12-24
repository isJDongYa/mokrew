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
import { installed } from './document-check.mjs';
import {strFromU8,strToU8} from 'fflate';
const { OOXML_NAMESPACE: ns } = await installed('document/dist/opc/ooxml/namespaces.js');
import {main,settings} from './docx-edition-inputs.mjs';

export const numbering='word/numbering.xml',targets=[main,settings,numbering];
export const mode='http://schemas.microsoft.com/office/word';
export function extensionText(parts,family,restart,missing){
  const strict=family==='strict',w=strict?ns.strictWordprocessingml:ns.wordprocessingml;
  const relation=strict?ns.strictRelationshipAttributes:ns.relationshipAttributes;
  const declarations='xmlns:w="'+w+'" xmlns:mc="'+ns.markupCompatibility+'" xmlns:ink="'+ns.word2010+
    '" xmlns:sect="'+ns.word2012+'"';
  const compat='<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="'+mode+'" w:val="15"/></w:compat>';
  parts[settings]=strToU8('<w:settings xmlns:w="'+w+'">'+compat+'</w:settings>');
  const level='<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>';
  parts[numbering]=strToU8('<w:numbering '+declarations+(missing==='number'?'':' mc:Ignorable="sect"')+'>'+
    '<w:abstractNum w:abstractNumId="1" sect:restartNumberingAfterBreak="'+restart+'">'+level+'</w:abstractNum>'+
    '<w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num></w:numbering>');
  const glow='<ink:glow ink:rad="63500"><ink:srgbClr ink:val="2366AA"/></ink:glow>';
  const section='<w:sectPr><sect:footnoteColumns w:val="2"/></w:sectPr>';
  const p=(n,text,ends=false)=>'<w:p ink:paraId="2000000'+n+'" ink:textId="3000000'+n+'"><w:pPr>'+
    '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'+(ends?section:'')+'</w:pPr>'+
    '<w:r><w:rPr>'+(n===1?glow:'')+'</w:rPr><w:t>'+text+'</w:t></w:r></w:p>';
  const ignored=missing==='paragraph'?'sect':missing==='section'?'ink':'ink sect';
  parts[main]=strToU8('<w:document '+declarations+' mc:Ignorable="'+ignored+'"><w:body>'+
    p(1,'Signal')+p(2,'Station',true)+p(3,'Resume')+section+'</w:body></w:document>');
  parts['_rels/.rels']=strToU8(strFromU8(parts['_rels/.rels']).replace(ns.relationshipAttributes,relation));
  const files=['settings','numbering'];
  parts['word/_rels/document.xml.rels']=strToU8('<Relationships xmlns="'+ns.relationships+'">'+
    files.map(f=>'<Relationship Id="r'+f+'" Type="'+relation+'/'+f+'" Target="'+f+'.xml"/>').join('')+'</Relationships>');
  parts['[Content_Types].xml']=strToU8(strFromU8(parts['[Content_Types].xml']).replace('</Types>',files.map(f=>
    '<Override PartName="/word/'+f+'.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.'+f+'+xml"/>'
  ).join('')+'</Types>'));
  return strFromU8(parts[main]);
}
