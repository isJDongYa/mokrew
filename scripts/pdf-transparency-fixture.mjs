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
import { writeFileSync } from 'node:fs';
import { join,resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

export const transparencyFixture='pdf-56-native-transparency-compositing.pdf';
export const width=528;
export const height=365;
const white=[255,255,255];
const blue=[30,90,190];
const copper=[200,60,30];
const amber=[224,170,95];
const green=[55,170,104];
const blend=(background,source,alpha)=>background.map((component,i)=>Math.round(component*(1-alpha)+source[i]*alpha));
const multiply=(background,source)=>background.map((component,i)=>Math.round(component*source[i]/255));
const fill=(color,x,y,w,h)=>`${color.map(channel=>channel/255).join(' ')} rg ${x} ${y} ${w} ${h} re f`;
const strip=(c1,c2)=>`${fill(c1,8,9,78,66)} ${fill(c2,41,24,77,53)}`;
const base=color=>fill(color,4,5,120,79);
const sourceWithClip='/Type /XObject /Subtype /Form /FormType 1 /BBox [0 0 129 87] ';
const group=(i,k=false,cs='DeviceRGB')=>`/Group << /Type /Group /S /Transparency /CS /${cs} /I ${i} /K ${k} >>`;
const controls='/Resources << /ExtGState << /Multiply 7 0 R /Half 8 0 R /Shape 9 0 R /Quarter 10 0 R >> >>';

const panels=[
 ['Page blend-mode array',base(amber)+' /Multiply gs '+fill(blue,30,22,71,52),[[43,33,multiply(amber,blue)],[17,26,amber]]],
 ['Isolated blend group',base(amber)+' /Iso Do',[[43,33,blue],[17,26,amber]]],
 ['Nonisolated blend group',base(amber)+' /Shared Do',[[43,33,multiply(amber,blue)],[17,26,amber]]],
 ['Knockout and opacity', '/Knockout Do', [[50,35,blend(white,blue,.5),true],[17,27,copper],[105,48,blend(white,blue,.5)]]],
 ['Knockout and alpha as shape','/ShapeKnockout Do',[[50,35,blend(copper,blue,.5)],[17,27,copper],[105,48,blend(white,blue,.5)]]],
 ['Nonisolated knockout over a colour',base(green)+' /SharedKnockout Do',[[50,35,blend(green,blue,.5),true],[17,27,copper],[105,48,blend(green,blue,.5)]]],
 ['Alpha mask on overlapping paints','/AlphaMask gs '+strip(copper,blue),[
   [17,34,blend(white,copper,.25)],[60,38,blend(blend(white,copper,.5),blue,.5)],[104,48,blue],[4,15,white],
 ]],
 ['Luminosity and backdrop','/LumaMask gs '+base(blue),[
   [18,45,blend(white,blue,.3)],[44,45,blend(white,blue,.59)],[72,45,blend(white,blue,.11)],[104,45,blend(white,blue,.25)],
 ]],
 ['Alpha transfer','/Negative gs '+base(blue),[
   [17,42,blend(white,blue,.75)],[60,42,blend(white,blue,.5)],[104,45,white],
 ]],
 ['Group opacity and local opacity','/Half gs /Composite Do',[[52,32,blend(white,blue,.25)],[15,26,white]]],
 ['Local graphics state inside mask','q /AlphaMask gs /Half gs '+fill(blue,12,8,108,67)+' Q '+fill(copper,13,75,120,7),
   [[17,36,blend(white,blue,.125)],[60,30,blend(white,blue,.25)],[102,30,blend(white,blue,.5)],[62,78,copper]]],
 ['Annotation appearance source','',[]],
];
const fmt=value=>Buffer.isBuffer(value)?value:Buffer.from(value,'latin1');
function stream(dict,content){
  const payload=fmt(content);
  return Buffer.concat([fmt(`<< ${dict} /Length ${payload.length} >>\nstream\n`),payload,fmt('\nendstream')]);
}
function container(objects){
  const chunks=[fmt('%PDF-2.0\n%\xE2\xE3\xCF\xD3\n')];
  const offsets=[];
  let length=chunks[0].length;
  for(const [i,value] of objects.entries()){
    offsets.push(length);
    const object=Buffer.concat([fmt(`${i+1} 0 obj\n`),fmt(value),fmt('\nendobj\n')]);
    chunks.push(object);
    length+=object.length;
  }
  const xref=['0000000000 65535 f ',...offsets.map(offset=>String(offset).padStart(10,'0')+' 00000 n ')];
  chunks.push(fmt(`xref\n0 ${xref.length}\n${xref.join('\n')}\ntrailer\n<< /Size ${xref.length} /Root 1 0 R >>\nstartxref\n${length}\n%%EOF\n`));
  return Buffer.concat(chunks);
}
const origin=index=>[index%4*132, height-114-Math.floor(index/4)*113];
export const transparencyProbes=panels.flatMap(([title,,probes],index)=> {
  const [pageX,pageY]=origin(index);
  return probes.map(([x,y,color,isoFormula])=>({title,x:pageX+x,y:height-pageY-y,color,tolerance:13,isoFormula}));
});
export function assertTransparencyPixels(getPixel,label,checkIsoFormula=true){
  const failures=[];
  for(const point of transparencyProbes){
    const actual=getPixel(point.x,point.y);
    if (!checkIsoFormula && point.isoFormula) continue;
    if(actual[3]!==255 || point.color.some((expected,i)=>Math.abs(expected-actual[i])>point.tolerance)) failures.push({...point,actual});
  }
  assert.deepEqual(failures,[],label);
}
export function buildTransparencyFixture(){
  const text=panels.map(([title,ops],i)=>{
    const [x,y]=origin(i);
    return `q 1 0 0 1 ${x} ${y} cm\nq 0 g BT /Caption 8 Tf 3 92 Td (${title}) Tj ET Q\n${ops}\nQ\n`;
  }).join('');
  const title='/Resources << /Font << /Caption 6 0 R >> /ExtGState << /Multiply 7 0 R /Half 8 0 R /AlphaMask 17 0 R /LumaMask 18 0 R /Negative 19 0 R >> '
    +'/XObject << /Iso 11 0 R /Shared 12 0 R /Knockout 13 0 R /ShapeKnockout 14 0 R /SharedKnockout 15 0 R /Composite 16 0 R >> >>';
  const knockout=(flag,state)=>stream(sourceWithClip+controls+group(flag,true),
    `${fill(copper,8,9,78,66)} /${state} gs ${fill(blue,41,24,77,53)}`);
  return container([
    '<< /Type /Catalog /Pages 2 0 R >>','<< /Type /Pages /Kids [3 0 R 4 0 R 24 0 R] /Count 3 >>',
    `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${width} ${height}] ${title} /Contents 5 0 R >>`,
    `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${width} ${height}] /Resources << /ExtGState << /Unused 7 0 R >> >> /Contents 23 0 R >>`,
    stream('',fill(white,0,0,width,height)+'\n'+text),
    '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>',
    '<< /Type /ExtGState /BM [/VendorUnsupported /Multiply /Normal] >>',
    '<< /Type /ExtGState /ca .5 /CA .7 /AIS false >>',
    '<< /Type /ExtGState /ca .5 /AIS true >>',
    '<< /Type /ExtGState /ca .25 >>',
    stream(sourceWithClip+controls+group(true),'/Multiply gs '+fill(blue,30,22,71,52)),
    stream(sourceWithClip+controls+group(false),'/Multiply gs '+fill(blue,30,22,71,52)),
    knockout(true,'Half'),knockout(true,'Shape'),knockout(false,'Half'),
    stream(sourceWithClip+controls+group(true),'/Half gs '+fill(blue,32,14,64,57)),
    '<< /Type /ExtGState /SMask << /S /Alpha /G 20 0 R >> >>',
    '<< /Type /ExtGState /SMask << /S /Luminosity /G 21 0 R /BC [.25 .25 .25] >> >>',
    '<< /Type /ExtGState /SMask << /S /Alpha /G 20 0 R /TR 22 0 R >> >>',
    stream(sourceWithClip+controls+group(true),`q /Quarter gs ${fill(white,0,0,36,87)} Q q /Half gs ${fill(white,36,0,54,87)} Q ${fill(white,90,0,39,87)}`),
    stream(sourceWithClip+controls+group(true),`${fill([255,0,0],2,0,26,87)} ${fill([0,255,0],28,0,31,87)} ${fill([0,0,255],59,0,27,87)}`),
    '<< /FunctionType 2 /Domain [0 1] /Range [0 1] /N 1 /C0 [1] /C1 [0] >>',
    stream('',fill(white,0,0,width,height)+' '+fill(blue,12,12,76,23)),
    `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${width} ${height}] /Resources << >> /Contents 23 0 R /Annots [25 0 R] >>`,
    '<< /Type /Annot /Subtype /Square /Rect [32 86 128 153] /F 4 /BM /Multiply /AP << /N 26 0 R >> >>',
    stream('/Type /XObject /Subtype /Form /BBox [0 0 96 67] /Resources << >>',fill(copper,8,7,78,49)),
  ]);
}
if(resolve(process.argv[1]??'')===fileURLToPath(import.meta.url))writeFileSync(join(resolve(process.argv[2]),transparencyFixture),buildTransparencyFixture());
