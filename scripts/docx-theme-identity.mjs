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
import {createHash} from 'node:crypto';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';

export const book=['docx-94-canal-shift-smartart-hierarchy.docx'];
export const themePart='word/theme/theme1.xml';
export const themeNamespace='http://schemas.microsoft.com/office/thememl/2012/main';
export const family={name:'Office Theme',id:'{2E142A2C-CD16-42D6-873A-C26D2A0506FA}',variantId:'{1BDDFF52-6CD6-40A5-AB3C-68EB2F1E4D0A}'};
export const obsoleteId='{48A66AF3-8363-4B15-BFE1-5C18A07B24C8}';
const hash=data=>createHash('sha256').update(data).digest('hex');
const sentinel='urn:local:theme-sibling';
const replace=(xml,from,to)=>{
  assert.equal(xml.split(from).length,2);
  return xml.replace(from,to);
};

export function themeCopy(bytes,modify=xml=>xml){
  assert.equal(hash(bytes),'a49c12be6ebe9b44ad28d89c89be5f61012679f4b348773a457f51c6e7fff414');
  const parts=unzipSync(bytes);
  let xml=replace(strFromU8(parts[themePart]),'<a:theme ',
    '<a:theme xmlns:family="'+themeNamespace+'" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="family" family:id="'+obsoleteId+'" ');
  xml=replace(xml,'<a:ext uri="{05A4C25C-085E-4340-85A3-A5531E510DB2}">','<a:ext uri="'+themeNamespace+'">');
  xml=replace(xml,'<thm15:themeFamily xmlns:thm15="'+themeNamespace+'"','<family:themeFamily');
  xml=replace(xml,'vid="'+family.variantId+'"/>','vid="'+family.variantId+'"><family:extLst><a:ext uri="'+sentinel+'">'+
    '<extra:label xmlns:extra="'+sentinel+'">keep</extra:label></a:ext></family:extLst></family:themeFamily>');
  parts[themePart]=strToU8(modify(xml));
  const part='word/document.xml';
  let text=replace(strFromU8(parts[part]),'<w:b/><w:sz w:val="40"/>','<w:b/><w:color w:val="7A283D"/><w:sz w:val="40"/>');
  text=replace(text,'<w:r><w:t>Inspection teams','<w:r><w:rPr><w:color w:val="FF00FF" w:themeColor="accent1"/></w:rPr><w:t>Inspection teams');
  parts[part]=strToU8(text);
  return zipSync(parts);
}

export function themeState(w){
  const {family,obsoleteId,colorName,fontName,palette}=w.themePalette;
  return {family,obsoleteId,colorName,fontName,accent:palette.accent1,runs:w.blocks.slice(0,2).map(b=>b.runs[0].color)};
}
export function checkTheme(bytes,input,{remove=false,derived=true}={}){
  const before=unzipSync(input),after=unzipSync(bytes);
  assert.deepEqual(Object.keys(after).sort(),Object.keys(before).sort());
  const changed=Object.keys(before).filter(p=>hash(before[p])!==hash(after[p]));
  assert.deepEqual(changed,[themePart]);
  const xml=strFromU8(after[themePart]);
  const original=strFromU8(before[themePart]);
  const remainder=s=>s.slice(s.indexOf('<a:extraClrSchemeLst'));
  assert.ok(remainder(original).includes(family.id));
  assert.equal(remainder(xml),remainder(original));
  if(derived){
    assert.ok(xml.includes(sentinel));assert.ok(xml.includes('>keep<'));
    assert.equal(xml.includes('family:id="'+obsoleteId+'"'),!remove);
  }
  if(remove)assert.equal(xml,replace(original,' family:id="'+obsoleteId+'"',''));
  return {source:hash(input),saved:hash(bytes),changed,extensions:hash(remainder(xml))};
}
