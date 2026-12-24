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
import { realpathSync,writeFileSync } from 'node:fs';
import { join,resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

export const annexQFixture='pdf-75-native-annex-q-transparency.pdf';
export const width=224,height=160;
export const expectations=[
  [false,[],[66,127,191]],[true,['nonstroke-alpha'],[160,191,223]],
  [false,[],[66,127,191]],[true,['stroke-alpha'],[160,191,223]],
  [true,['transparency-group'],[66,127,191]],[true,['image-soft-mask'],[184,207,231]],
  [true,['nonstroke-alpha'],[160,191,223]],[true,['annotation-blend-mode'],[66,107,96]],
  [true,['transparency-group'],[66,127,191]],[true,['nonstroke-alpha'],[160,191,223]],
  [false,[],[66,127,191]],[true,['nonstroke-alpha'],[160,191,223]],
];
const latin=value=>Buffer.isBuffer(value)?value:Buffer.from(value,'latin1');
const stream=(dict,body)=>{
  const data=latin(body);
  return Buffer.concat([latin(`<< ${dict} /Length ${data.length} >>\nstream\n`),data,latin('\nendstream')]);
};
export function buildAnnexQFixture(){
  const objs=['<< /Type /Catalog /Pages 2 0 R >>',''];
  const add=value=>{objs.push(value);return objs.length+' 0 R';};
  const half=add('<< /Type /ExtGState /ca .5 >>');
  const stroke=add('<< /Type /ExtGState /CA .5 >>');
  const reset=add('<< /Type /ExtGState /CA 1 /ca 1 /BM /Normal /SMask /None >>');
  const background='1 1 1 rg 0 0 224 160 re f';
  const blue='.26 .498 .75 rg';
  const block=blue+' 30 36 164 88 re f';
  const formGroup=add(stream('/Type /XObject /Subtype /Form /BBox [0 0 224 160] /Resources << >> /Group << /S /Transparency /I true /CS /DeviceRGB >>',block));
  const alphaMask=add(stream('/Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceGray /BitsPerComponent 8',Buffer.from([96])));
  const bitmap=add(stream(`/Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceRGB /BitsPerComponent 8 /SMask ${alphaMask}`,Buffer.from([66,127,191])));
  const glyph=add(stream('',`1600 0 d0 /Half gs ${blue} 200 260 1100 650 re f`));
  const type3=add(`<< /Type /Font /Subtype /Type3 /FontBBox [0 0 1600 1000] /FontMatrix [.001 0 0 .001 0 0] /FirstChar 65 /LastChar 65 /Widths [1600]
    /Encoding << /Differences [65 /A] >> /CharProcs << /A ${glyph} >> /Resources << /ExtGState << /Half ${half} >> >> >>`);
  const appearance=add(stream('/Type /XObject /Subtype /Form /BBox [0 0 164 88] /Resources << >>',blue+' 0 0 164 88 re f'));
  const darkAnnotation=add(`<< /Type /Annot /Subtype /Square /F 4 /Rect [30 36 194 124] /BM /Multiply /AP << /N ${appearance} >> >>`);
  const rolloverAnnotation=add(`<< /Type /Annot /Subtype /Square /F 4 /Rect [30 36 194 124] /AP << /N ${appearance} /R ${formGroup} >> >>`);
  const pattern=add(stream(`/Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 20 20] /XStep 20 /YStep 20
    /Resources << /ExtGState << /Half ${half} >> >>`,`/Half gs ${blue} 0 0 20 20 re f`));
  const softGroup=add(stream('/Type /XObject /Subtype /Form /BBox [0 0 224 160] /Group << /S /Transparency /I true /CS /DeviceGray >> /Resources << >>','.5 g 0 0 224 160 re f'));
  const soft=add(`<< /Type /ExtGState /SMask << /S /Luminosity /G ${softGroup} >> >>`);
  const allResources=`<< /ExtGState << /Half ${half} /StrokeHalf ${stroke} /Reset ${reset} /Soft ${soft} >> /XObject << /Form ${formGroup} /Image ${bitmap} >>
    /Font << /Glyph ${type3} >> /Pattern << /Tiles ${pattern} >> >>`;
  const page=(content,extras='')=>{
    const contents=add(stream('',background+'\n'+content));
    return add(`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${width} ${height}] /Resources ${allResources} /Contents ${contents} ${extras} >>`);
  };
  const kids=[page(block),page('/Half gs '+block),page('/StrokeHalf gs '+block),page('/StrokeHalf gs .26 .498 .75 RG 18 w 30 80 m 194 80 l S'),
    page('/Form Do'),page('q 164 0 0 88 30 36 cm /Image Do Q'),page('BT /Glyph 120 Tf 1 0 0 1 17 8 Tm (A) Tj ET'),
    page('1 .84 .5 rg 30 36 164 88 re f',`/Annots [${darkAnnotation}]`),page('',`/Annots [${rolloverAnnotation}]`),
    page('/Pattern cs /Tiles scn 30 36 164 88 re f'),page('/Soft gs /Reset gs '+block),
    page('/Half gs '+block,'/Group << /S /Transparency /CS /DeviceRGB >>')];
  objs[1]=`<< /Type /Pages /Kids [${kids.join(' ')}] /Count ${kids.length} >>`;
  const pieces=[latin('%PDF-2.0\n%\xE2\xE3\xCF\xD3\n')];
  const xref=['0000000000 65535 f '];
  let size=pieces[0].length;
  for(const [index,body] of objs.entries()){
    xref.push(String(size).padStart(10,'0')+' 00000 n ');
    const item=Buffer.concat([latin(`${index+1} 0 obj\n`),latin(body),latin('\nendobj\n')]);
    pieces.push(item);
    size+=item.length;
  }
  pieces.push(latin(`xref\n0 ${xref.length}\n${xref.join('\n')}\ntrailer\n<< /Size ${xref.length} /Root 1 0 R >>\nstartxref\n${size}\n%%EOF\n`));
  return Buffer.concat(pieces);
}

if(process.argv[1] && realpathSync(process.argv[1])===fileURLToPath(import.meta.url)){
  writeFileSync(join(resolve(process.argv[2]),annexQFixture),buildAnnexQFixture());
}
