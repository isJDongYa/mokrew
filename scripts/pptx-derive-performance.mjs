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
import { unzipSync, zipSync } from 'fflate';

export function derive(count,source,mtime=undefined) {
  const parts=unzipSync(source);
  const manifest='[Content_Types].xml', main='ppt/presentation.xml', rels='ppt/_rels/presentation.xml.rels';
  const xml=part=>Buffer.from(parts[part]).toString();
  const ids=xml(main).match(/<p:sldId\b[^>]+\/>/gu);
  assert.equal(ids.length,4);
  // Place the page with audio/video last. Each repeated slide gets independent
  // identity, geometry, text and a relationship to the original design.
  const first=ids.shift(), links=[], overrides=[];
  const own=xml('ppt/slides/_rels/slide3.xml.rels').replace(/<Relationship\b[^>]*\/notesSlide"[^>]*\/>/gu,'');
  for(let i=5;i<=count;i++) {
    const key='bench'+i, part='ppt/slides/slide'+i+'.xml';
    ids.push('<p:sldId id="'+(255+i)+'" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="'+key+'"/>');
    links.push('<Relationship Id="'+key+'" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="/'+part+'"/>');
    overrides.push('<Override PartName="/'+part+'" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>');
    parts[part]=parts['ppt/slides/slide3.xml'];
    parts['ppt/slides/_rels/slide'+i+'.xml.rels']=Buffer.from(own);
  }
  parts[main]=Buffer.from(xml(main).replace(/<p:sldIdLst>[\s\S]*?<\/p:sldIdLst>/u,'<p:sldIdLst>'+ids.join('')+first+'</p:sldIdLst>'));
  parts[rels]=Buffer.from(xml(rels).replace('</Relationships>',links.join('')+'</Relationships>'));
  parts[manifest]=Buffer.from(xml(manifest).replace('</Types>',overrides.join('')+'</Types>'));
  return zipSync(parts,{level:1,...(mtime===undefined?{}:{mtime})});
}
