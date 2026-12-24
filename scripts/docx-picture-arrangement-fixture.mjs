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

export const arrangementSource='docx-01-operations-handbook.docx';

// Keep the original relationship, PNG and page setup. Isolate the anchors
// from text flow and give the shared picture three independent transforms.
export function arrangePictures(xml) {
  const image=xml.match(/<w:drawing>.*?<\/w:drawing>/u)?.[0];
  assert.ok(image);
  const picture=(id,x,y,w,h,lock)=>image
    .replaceAll('wp:inline','wp:anchor')
    .replace('><wp:extent', ' simplePos="0" relativeHeight="'+(id+10)+'" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">'+
      '<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>'+x*12700+'</wp:posOffset></wp:positionH>'+
      '<wp:positionV relativeFrom="page"><wp:posOffset>'+y*12700+'</wp:posOffset></wp:positionV><wp:extent')
    .replaceAll(/cx="\d+" cy="\d+"/gu,'cx="'+w*12700+'" cy="'+h*12700+'"')
    .replace('<wp:docPr id="1" name="Picture 1"','<wp:wrapNone/><wp:docPr id="'+id+'" name="Plot '+id+'"')
    .replace('noChangeAspect="1"','noChangeAspect="'+Number(lock)+'"');
  const objects=picture(1,70,87,115,46,true)+picture(2,182,223,80,72,false)+picture(3,366,378,130,60,true);
  return xml.replace(/<w:body>.*?(?=<w:sectPr\b)/u,
    '<w:body><w:p><w:r><w:t>Three separate plots</w:t></w:r><w:r>'+objects+'</w:r></w:p>');
}
