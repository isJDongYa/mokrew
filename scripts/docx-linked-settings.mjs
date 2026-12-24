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
// Only derivatives of the three audited sources. Do not open any authored
// external target; these names exist only as OOXML relationship values.
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {strFromU8,strToU8,zipSync,unzipSync} from 'fflate';
import {mailMergeFixtures} from './docx-mail-merge-cases.mjs';

export const frames='docx-48-frameset-register.docx';
export const transform='docx-39-west-reach-calibration-release.docx';
export const [letter,,roster]=mailMergeFixtures;
export const sourceHashes={
  [frames]:'7332288cdcb99054d700d2f29f41e413c6168c70b8e700b987cbaef113e08994',
  [transform]:'1bc40bcbcb26d967393f989259f832e3c668afe4a3900dc799a8301ddaff8e3d',
  [letter]:'ba444a1b4f009a23e552aa35fb2fd39a34095f62124139c9f7bc6eeedfda8a48',
  [roster]:'21df852c077cbacce62f4454b2dae6c96f6c01ccab83730b94736a54b212cfed',
};
export const main='word/document.xml',links='word/_rels/document.xml.rels';
export const settings='word/settings.xml',settingsLinks='word/_rels/settings.xml.rels';
export const web='word/webSettings.xml',webLinks='word/_rels/webSettings.xml.rels';
export const relation='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
export const strict='http://purl.oclc.org/ooxml/officeDocument/relationships';
export const description='https://example.invalid/operations/relief.txt';
export const columns='https://example.invalid/mail/columns.csv';
export const rows='https://example.invalid/mail/rows.csv';
export const xsl='https://example.org/west-reach/transforms/summary.xsl';
export const chapter='docx-48-subdocument-chapter.docx';
export const archive=parts=>zipSync(parts,{mtime:new Date(2001,0,1)});
export const verified=(name,bytes)=>{
  assert.equal(createHash('sha256').update(bytes).digest('hex'),sourceHashes[name],name);
  return bytes;
};
export function replace(parts,part,before,after){
  const input=strFromU8(parts[part]),output=input.replace(before,after);
  assert.notEqual(input,output,part+' '+String(before));
  parts[part]=strToU8(output);
}
export const link=(id,type,target,external=true)=>
  '<Relationship Id="'+id+'" Type="'+type+'" Target="'+target+'" TargetMode="'+(external?'External':'Internal')+'"/>';

export function frameDocument(bytes){
  const parts=unzipSync(verified(frames,bytes));
  const anchor='<w:sourceFileName r:id="rFrameArchiveMissing"/>';
  replace(parts,web,anchor,'<w:title w:val="Relief archive"/><w:longDesc r:id="rReliefNote"/>'+anchor);
  replace(parts,web,'<w:allowPNG/>','<w:encoding w:val="GB18030"/><w:allowPNG/>');
  replace(parts,webLinks,'</Relationships>',link('rReliefNote',relation+'/hyperlink',description)+'</Relationships>');
  return archive(parts);
}

export function transformDocument(bytes,enabled=true){
  const parts=unzipSync(verified(transform,bytes));
  replace(parts,settings,'<w:saveThroughXslt','<w:useXSLTWhenSaving w:val="'+enabled+'"/><w:saveThroughXslt');
  return archive(parts);
}

export function addHeader(parts,target=columns){
  const anchor='<w:headerSource r:id="rHeader"/>';
  const where=strFromU8(parts[settings]).includes('<w:odso>')?'<w:odso>':'</w:mailMerge>';
  replace(parts,settings,where,anchor+where);
  replace(parts,settingsLinks,'</Relationships>',link('rHeader',relation+'/mailMergeHeaderSource',target)+'</Relationships>');
}
export function headerDocument(bytes){
  const parts=unzipSync(verified(letter,bytes));
  replace(parts,settingsLinks,/Target="[^"]+"/u,'Target="'+rows+'"');
  addHeader(parts);
  const mapping='<w:odso><w:src r:id="rId88"/><w:fHdr w:val="false"/>'+
    '<w:fieldMapData><w:type w:val="dbColumn"/><w:name w:val="Recipient"/>'+
    '<w:mappedName w:val="Unique"/><w:column w:val="0"/></w:fieldMapData></w:odso>';
  replace(parts,settings,'</w:mailMerge>',mapping+'</w:mailMerge>');
  return archive(parts);
}
