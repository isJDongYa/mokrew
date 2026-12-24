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
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { installed } from './document-check.mjs';
const { parseOoxmlXml, serializeOoxmlXml, findOoxmlElements, firstOoxmlElement, getOoxmlAttribute } = await installed('document/dist/opc/ooxml/xmlAst.js');

// Model a file saved by an external report producer. Only the persisted numeric outputs
// change. The native cache and the stale dependent formulas are left for the reader to verify.
export function withPivotOutputs(session, changes) {
  const sheets=session.ast().workbook.sheets;
  const parts=unzipSync(session.serialize());
  for(const {sheetId,cell,content} of changes){
    const path=sheets.find(item=>item.id===sheetId).partPath;
    const document=parseOoxmlXml(strFromU8(parts[path]),path);
    const root=document.children.find(item=>item.kind==='element');
    const ns=root.name.namespaceUri;
    const target=findOoxmlElements(root,ns,'c').find(node=>getOoxmlAttribute(node,'','r')===cell);
    assert.ok(target && !firstOoxmlElement(target,ns,'f'),cell+' must be a persisted report cell');
    const value=firstOoxmlElement(target,ns,'v');
    assert.ok(value && Number.isFinite(content.value));
    value.children=[{kind:'text',value:String(content.value)}];
    parts[path]=strToU8(serializeOoxmlXml(document));
  }
  return zipSync(parts);
}
