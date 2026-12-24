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

const main='word/document.xml';
function variant(bytes,edit) {
  const parts=unzipSync(bytes),xml=strFromU8(parts[main]);
  const result=edit(xml);
  assert.notEqual(result,xml);
  parts[main]=strToU8(result);
  return Buffer.from(zipSync(parts,{level:2,mtime:new Date(2026,0,1)}));
}

// The same three positions as the source, with one horizontal position
// and two vertical positions expressed relative to the margins.
export function mixedAxes(bytes) {
  return variant(bytes,xml=>{
    let index=-1;
    const result=xml.replace(/<wp:position([HV]) relativeFrom="page"><wp:posOffset>(-?\d+)<\/wp:posOffset>/gu,(str,axis,value)=>{
      if(![2,3,5].includes(++index))return str;
      const position=Number(value)-(axis==='H'?90:72)*12700;
      return str.replace('"page"','"margin"').replace('>'+value+'<','>'+position+'<');
    });
    assert.equal(index,5);
    return result;
  });
}

export function rotatedTree(bytes) {
  return variant(bytes,xml=>xml
    .replace('<wp:inline>','<wp:anchor simplePos="0" relativeHeight="110" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">'
      +'<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>1778000</wp:posOffset></wp:positionH>'
      +'<wp:positionV relativeFrom="page"><wp:posOffset>2286000</wp:posOffset></wp:positionV>')
    .replace('</wp:inline>','</wp:anchor>').replace('<wp:docPr id="75"','<wp:wrapNone/><wp:docPr id="75"')
    .replace('<wpg:grpSpPr><a:xfrm>','<wpg:grpSpPr><a:xfrm rot="5400000" flipH="1">'));
}
