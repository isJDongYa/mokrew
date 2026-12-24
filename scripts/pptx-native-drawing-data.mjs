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
import { unzipSync,zipSync } from 'fflate';

export const a = 'http://schemas.openxmlformats.org/drawingml/2006/main';
export const a14 = 'http://schemas.microsoft.com/office/drawing/2010/main';
export const a15 = 'http://schemas.microsoft.com/office/drawing/2012/main';
export const mc = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
export const xml1 = 'ppt/slides/slide1.xml';
export const utf8 = data=>Buffer.from(data).toString();
export const ext = (body,uri) => '<a:ext uri="'+uri+'">'+body+'</a:ext>';
export const wrap = list => '<a:extLst xmlns:a="'+a+'">'+list+'</a:extLst>';
export const replace = (pkg,key,pattern,change) => {
  const before=utf8(pkg[key]),after=before.replace(pattern,change);
  assert.notEqual(after,before,'fixture pattern in '+key);
  pkg[key]=Buffer.from(after);
};
export const dormant = {
  hiddenFill:'<a14:hiddenFill><a:solidFill><a:srgbClr val="20AB7D"/></a:solidFill></a14:hiddenFill>',
  hiddenEffects:'<a14:hiddenEffects><a:effectLst><a:glow rad="38100"><a:srgbClr val="00FF66"/></a:glow></a:effectLst></a14:hiddenEffects>',
  hiddenLine:'<a14:hiddenLine w="25400" cap="rnd"><a:solidFill><a:srgbClr val="114477"/></a:solidFill><a:prstDash val="dash"/></a14:hiddenLine>',
  hiddenScene3d:'<a14:hiddenScene3d><a:camera prst="perspectiveFront"/><a:lightRig rig="threePt" dir="t"/></a14:hiddenScene3d>',
  hiddenSp3d:'<a14:hiddenSp3d extrusionH="76200" prstMaterial="metal"><a:bevelT w="12700" h="38100" prst="circle"/></a14:hiddenSp3d>',
};

export function dormantFixture(bytes,visible=false) {
  const pkg=unzipSync(bytes);
  const list=Object.entries(dormant).map(([key,xml])=>ext(xml,'urn:fixture:'+key)).join('');
  replace(pkg,xml1,/<p:sp><p:nvSpPr><p:cNvPr id="2"[^]*?<\/p:spPr>/u,shape=>{
    if(visible)shape=shape.replace(/<a:noFill xmlns:a="[^"]+" \/>/u,
      '<a:solidFill xmlns:a="'+a+'"><a:srgbClr val="CC4499"/></a:solidFill>');
    return shape.replace('</p:spPr>',wrap(list).replace('<a:extLst ','<a:extLst xmlns:a14="'+a14+'" ')+'</p:spPr>');
  });
  return Buffer.from(zipSync(pkg));
}
