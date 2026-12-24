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
import {strFromU8,strToU8,zipSync,unzipSync} from 'fflate';
const main='word/document.xml',theme='word/theme/theme1.xml';
const a='http://schemas.openxmlformats.org/drawingml/2006/main';
const shapeNs='http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
const geometry='<a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="381000"/></a:xfrm><a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom>';
const ref=(name,idx,color)=>'<a:'+name+'Ref idx="'+idx+'"><a:schemeClr val="'+color+'"/></a:'+name+'Ref>';
function shape(id,fixed=false){
  const fixedStyle=fixed?'<a:solidFill><a:srgbClr val="98432B"/></a:solidFill><a:ln w="8888"><a:solidFill><a:srgbClr val="521220"/></a:solidFill></a:ln><a:effectLst/>':'';
  return '<w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="381000"/><wp:docPr id="'+id+'" name="Theme reference '+id+'"/>'+
    '<a:graphic xmlns:a="'+a+'"><a:graphicData uri="'+shapeNs+'"><wsh:wsp xmlns:wsh="'+shapeNs+'">'+
    '<wsh:cNvSpPr/><wsh:spPr>'+geometry+fixedStyle+'</wsh:spPr><wsh:style>'+
    ref('ln',1,'accent1')+ref('fill',1,'accent2')+ref('effect',1,'accent1')+ref('font','major','tx1')+
    '</wsh:style><wsh:bodyPr/></wsh:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
}
export function themedCopy(bytes){
  const parts=unzipSync(bytes),data=strFromU8(parts[main]);
  assert.ok(data.includes('<w:sectPr'));
  const east=(major,word)=>'<w:p><w:r><w:rPr><w:rFonts w:eastAsiaTheme="'+(major?'majorEastAsia':'minorEastAsia')+'"/></w:rPr><w:t>'+word+'</w:t></w:r></w:p>';
  parts[main]=strToU8(data.replace('<w:sectPr',east(true,'标题示例')+east(false,'正文示例')+'<w:p>'+shape(88)+shape(89,true)+'</w:p><w:sectPr'));
  parts[theme]=strToU8(strFromU8(parts[theme]).replace('<a:effectLst>','<a:effectLst><a:glow rad="9400"><a:srgbClr val="219CBB"/></a:glow>'));
  return Buffer.from(zipSync(parts,{level:2,mtime:new Date(2026,0,1)}));
}

// Resolve an exchange against the unmodified theme. Applying mappings in
// sequence would accidentally give both references the same destination.
export function mappedThemeCopy(bytes,order=[]){
  const parts=unzipSync(themedCopy(bytes)),settings='word/settings.xml';
  const source=strFromU8(parts[settings]);
  for(const k of [1,2])assert.ok(source.includes('w:accent'+k+'="accent'+k+'"'));
  parts[settings]=strToU8(source.replace(/w:accent([12])="accent\1"/gu,(_,k)=>'w:accent'+k+'="accent'+(3-k)+'"'));
  if(order.length){
    const input=strFromU8(parts[main]);
    const transforms=order.map(op=>'<a:'+op+' val="50000"/>').join('');
    const after=input.replace('<a:lnRef idx="1"><a:schemeClr val="accent1"/>',
      '<a:lnRef idx="1"><a:schemeClr val="accent1">'+transforms+'</a:schemeClr>');
    assert.notEqual(after,input);parts[main]=strToU8(after);
  }
  return Buffer.from(zipSync(parts,{level:2,mtime:new Date(2026,0,1)}));
}
