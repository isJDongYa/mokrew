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
import { deflateSync } from 'node:zlib';

export const tilesFixture='pdf-69-native-large-raster-tiles.pdf';
export const width=1440, height=960;
export const movedX=120;
const sourceWidth=3600, sourceHeight=2400;
const colors=[[24,106,176],[194,84,57],[28,152,118],[166,62,138],[209,152,49],[57,77,129]];
const sourcePixel=(x,y)=>x%60<8 && y%48<27 ? [15,24,34]
  : colors[(Math.floor(x/450)+2*Math.floor(y/400))%colors.length];
export const probes=[[270,758],[990,236],[1330,815],[90,541],[1099,83]];
export function expectedColor(x,y,moved=false) {
  const placed=x-(moved ? movedX : 0);
  return placed<0 ? [255,255,255] : sourcePixel(Math.floor(placed/width*sourceWidth),Math.floor((height-y)/height*sourceHeight));
}

const latin=value=>Buffer.isBuffer(value)?value:Buffer.from(value,'latin1');
function stream(value,dict='') {
  const data=latin(value);
  return Buffer.concat([latin(`<< ${dict} /Length ${data.length} >>\nstream\n`),data,latin('\nendstream')]);
}
export function buildRasterTilesFixture() {
  const image=Buffer.alloc(sourceWidth*sourceHeight*3);
  for(let y=0;y<sourceHeight;y++) for(let x=0;x<sourceWidth;x++) image.set(sourcePixel(x,y),(y*sourceWidth+x)*3);
  const objects=[
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
    `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${width} ${height}] /Resources << /XObject << /Plate 5 0 R >> /ExtGState << /Overlay 6 0 R >> >> /Contents 4 0 R >>`,
    stream(`1 1 1 rg 0 0 ${width} ${height} re f\nq ${width} 0 0 ${height} 0 0 cm /Plate Do Q\nq /Overlay gs .2 .44 .55 rg 432 409 215 116 re f Q`),
    stream(deflateSync(image),`/Type /XObject /Subtype /Image /Width ${sourceWidth} /Height ${sourceHeight} /BitsPerComponent 8 /ColorSpace /DeviceRGB /Filter /FlateDecode /Interpolate false`),
    '<< /Type /ExtGState /ca 0.48 /BM /Multiply >>',
  ];
  const blocks=[latin('%PDF-2.0\n%\xE2\xE3\xCF\xD3\n')];
  const xref=['0000000000 65535 f '];
  let size=blocks[0].length;
  for (const [index,obj] of objects.entries()) {
    xref.push(String(size).padStart(10,'0')+' 00000 n ');
    const body=Buffer.concat([latin(`${index+1} 0 obj\n`),latin(obj),latin('\nendobj\n')]);
    blocks.push(body);
    size+=body.length;
  }
  blocks.push(latin(`xref\n0 ${xref.length}\n${xref.join('\n')}\ntrailer\n<< /Size ${xref.length} /Root 1 0 R >>\nstartxref\n${size}\n%%EOF\n`));
  return Buffer.concat(blocks);
}

if (process.argv[1] && realpathSync(process.argv[1])===fileURLToPath(import.meta.url)) {
  writeFileSync(join(resolve(process.argv[2]),tilesFixture),buildRasterTilesFixture());
}
