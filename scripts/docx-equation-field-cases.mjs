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
import {fieldDocument,filename,main} from './docx-intrinsic-fields.mjs';
import {strFromU8,unzipSync,zipSync,strToU8} from 'fflate';

export const samples=[filename];
export const equations=[
  ['\\f(1,2)','1/2'],
  ['\\f(1,\\f(2,3))','1/(2/3)'],
  ['\\r(3,\\f(a,b))','√(3&a/b)'],
  ['\\f(\\r(,x),\\b(y+z))','(√(x))/((y+z))'],
  ['\\f(1,5;2,0)','1,5/2,0'],
  ['\\f(a\\,b,c)','(a,b)/c'],
  ['\\f(1,2)+\\r(,x)','1/2+√(x)'],
  ['\\f(1,2,3)',undefined],
  ['\\f(8,9)',undefined],
];
export const transform=mode=>source=>{
  const options={name:'EQ',levels:equations.map(()=>0),switches:equations.map(([code])=>' '+code)};
  const title='<w:p w14:paraId="E014CDDE"><w:r><w:t>Equation field register</w:t></w:r></w:p>';
  let xml=fieldDocument(source,[options],mode).replace('<w:body>','<w:body>'+title);
  const key=mode==='simple'?'<w:fldSimple ':'<w:fldChar w:fldCharType="begin"';
  const at=xml.lastIndexOf(key);
  if(at<0)throw Error('locked equation not found');
  xml=xml.slice(0,at)+xml.slice(at).replace(key,key+' w:fldLock="1" ');
  return xml;
};
export function input(bytes,mode) {
  const parts=unzipSync(bytes);
  parts[main]=strToU8(transform(mode)(strFromU8(parts[main])));
  return zipSync(parts);
}
