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
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';

export const form='docx-06-content-controls.docx';
export const release='docx-39-west-reach-calibration-release.docx';
export const main='word/document.xml',linkPart='word/webextensions/permit.xml';
const pane='word/webextensions/taskpanes.xml';
const relation='http://schemas.microsoft.com/office/2011/relationships/';
const media='application/vnd.ms-office.';
const namespace='http://schemas.microsoft.com/office/webextensions/';
export const id=n=>'word:content-control:'+main+':'+n;
const binding=(n,label)=>'<we:binding id="'+label+'" type="text" appref="'+n+'"/>';

export function addLinks(parts){
  const rewrite=(file,fn)=>parts[file]=strToU8(fn(strFromU8(parts[file])));
  rewrite(main,xml=>xml.replace('mc:Ignorable="','xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" mc:Ignorable="w15 ')
    .replace('<w:id w:val="700"/>','<w:id w:val="700"/><w15:webExtensionCreated/><w15:webExtensionLinked w:val="0"/>')
    .replace('<w:id w:val="701"/>','<w:id w:val="701"/><w15:webExtensionLinked w:val="on"/>')
    .replace('<w:id w:val="702"/>','<w:id w:val="702"/><w15:webExtensionLinked/><w15:webExtensionCreated w:val="0"/>'));
  rewrite('[Content_Types].xml',xml=>xml.replace('</Types>',
    '<Override PartName="/'+pane+'" ContentType="'+media+'webextensiontaskpanes+xml"/>'+
    '<Override PartName="/'+linkPart+'" ContentType="'+media+'webextension+xml"/></Types>'));
  rewrite('_rels/.rels',xml=>xml.replace('</Relationships>',
    '<Relationship Id="rPermit" Type="'+relation+'webextensiontaskpanes" Target="'+pane+'"/></Relationships>'));
  parts[pane]=strToU8('<p:taskpanes xmlns:p="'+namespace+'taskpanes/2010/11" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'+
    '<p:taskpane dockstate="right" visibility="0" width="340" row="0"><p:webextensionref r:id="rLocal"/></p:taskpane></p:taskpanes>');
  parts['word/webextensions/_rels/taskpanes.xml.rels']=strToU8('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+
    '<Relationship Id="rLocal" Type="'+relation+'webextension" Target="permit.xml"/></Relationships>');
  parts[linkPart]=strToU8('<we:webextension xmlns:we="'+namespace+'webextension/2010/11" id="{71F405E9-7FD0-4E7F-9F38-46A9BBCFFD7B}">'+
    '<we:reference id="inspection" version="1" store="offline" storeType="Filesystem"/><we:alternateReferences/><we:properties/><we:bindings>'+
    binding(700,'station')+binding(701,'date')+binding(700,'station-print')+binding(808,'other')+
    '</we:bindings><we:snapshot/></we:webextension>');
  return parts;
}
export const fixture=data=>zipSync(addLinks(unzipSync(data)));
export const facts=w=>w.contentControls.map(({id,title,tag,text,lock,webExtension,parentContentControlId,type})=>
  ({id,title,tag,text,lock,webExtension,parentContentControlId,type}));
export function checkRemoval(initial,after,removed,mode) {
  const before=unzipSync(initial),saved=unzipSync(after);
  const original=strFromU8(before[linkPart]),changed=strFromU8(saved[linkPart]);
  assert.equal(changed,original.replaceAll(new RegExp('<we:binding [^>]*appref="'+removed+'"/>','gu'),''));
  for (const [part,bytes] of Object.entries(before))if(![main,linkPart].includes(part)){
    if(mode==='full' && /\.(?:xml|rels)$/iu.test(part)) {
      // Full compilation normalizes lexical forms such as declaration quotes.
      const semantic=data=>strFromU8(data).replace(/^<\?xml[^?]*\?>/u,'').trim();
      assert.equal(semantic(saved[part]),semantic(bytes),part);
    }else assert.deepEqual(saved[part],bytes,part);
  }
  const xml=strFromU8(saved[main]);
  assert.ok(!xml.includes('<w:id w:val="'+removed+'"/>'));
  assert.ok(xml.includes('NB-012'));assert.ok(xml.includes('<w15:webExtensionCreated w:val="0"/>'));
  return {bindings:[...changed.matchAll(/<we:binding id="([^"]+)"/gu)].map(m=>m[1])};
}
const formatLock='http://schemas.microsoft.com/office/word/2024/wordml/sdtformatlock';
export function withFormattingLock(xml,allowed='1',lock='sdtContentLocked'){
  const original='<w:id w:val="3906"/><w:lock w:val="sdtLocked"/>';
  assert.ok(xml.includes(original));
  return xml.replace('mc:Ignorable="','xmlns:fl="'+formatLock+'" mc:Ignorable="fl ')
    .replace(original,'<w:id w:val="3906"/><w:lock w:val="'+lock+'" fl:formattingAllowed="'+allowed+'"/>');
}
export function lockCopy(bytes,allowed,lock) {
  const parts=unzipSync(bytes);parts[main]=strToU8(withFormattingLock(strFromU8(parts[main]),allowed,lock));
  return zipSync(parts);
}
export function controlRuns(word,n){
  return word.blocks.flatMap(p=>p.runs?.flatMap(r=>r.contentControl?.id===id(n)
    ? [[r.text,!!r.bold,!!r.italic,r.color]]:[])??[]);
}
