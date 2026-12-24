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
import { mkdirSync, writeFileSync } from 'node:fs';
import { resolve, dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';

export const graphicsFixture = 'pdf-39-native-graphics-operator-atlas.pdf';
export const graphicsDiagnosticFixture = 'comparison-39-malformed-graphics-operators.pdf';
export const atlasWidth = 720;
const columns = 6;
const cellWidth = 120;
const cellHeight = 94;
const rgbBlue = '0.16 0.32 0.72';
const rgbGreen = '0.16 0.64 0.35';
const rgbRed = '0.75 0.16 0.18';
const color = {
  blue: rgbBlue, green: rgbGreen, red: rgbRed, white: '1 1 1', black: '0 0 0',
};
export const expectedColors = Object.fromEntries(Object.entries(color).map(([key,value]) =>
  [key, value.split(' ').map(component => Math.round(Number(component) * 255))]));
const donut = '12 12 78 58 re 35 28 32 24 re';
const triangle = '22 18 m 82 18 l 55 61 l';
const sameTriangle = '22 18 m 82 18 l 55 61 l h';
const draw = (line,colorName) => color[colorName] + ' rg ' + line;
const combine = operation => rgbBlue + ' rg ' + rgbRed + ' RG 4 w ' + donut + ' ' + operation;
const graphics = [
  ['q and Q', `${rgbBlue} rg q ${rgbRed} rg 12 14 28 52 re f Q 58 14 28 52 re f`, [[22,32,'red'],[68,32,'blue']]],
  ['cm composition', `1 0 0 1 16 15 cm 2 0 0 1 0 0 cm ${draw('7 10 20 25 re f','blue')}`,
    [[32,35,'blue'],[17,35,'white'],[72,35,'white']]],
  ['w J', `${rgbBlue} RG 12 w 0 J 24 19 m 72 19 l S 1 J 24 39 m 72 39 l S 2 J 24 60 m 72 60 l S`,
    [[22,19,'white'],[28,21,'blue'],[28,28,'white'],[21,39,'blue'],[19,64,'blue']]],
  ['j M', `${rgbBlue} RG 9 w 0 j 10 M 7 22 m 19 59 l 31 22 l S 1 M 40 22 m 52 59 l 64 22 l S 1 j 72 22 m 84 59 l 96 22 l S`,
    [[19,67,'blue'],[52,66,'white'],[84,61,'blue']]],
  ['d', `${rgbBlue} RG 7 w [12 8] 4 d 13 35 m 101 35 l S`, [[16,35,'blue'],[24,35,'white'],[32,35,'blue'],[45,35,'white']]],
  ['i', `${rgbBlue} RG 4 w 1 i 9 20 m 17 63 35 63 43 20 c S 18 i 58 20 m 66 63 84 63 92 20 c S`,
    [[26,52,'blue'],[75,52,'blue']]],
  ['ri and gs', `/RelativeColorimetric ri ${rgbBlue} rg /Half gs 22 20 75 35 re f /AbsoluteColorimetric ri`,
    [[55,36,[148,168,220]]]],
  ['m l S', `${rgbBlue} RG 6 w 15 18 m 50 18 l S 61 28 m 93 65 l S`, [[21,18,'blue'],[78,48,'blue'],[52,22,'white']]],
  ['c', `${rgbBlue} RG 6 w 15 20 m 30 63 80 63 95 20 c S`, [[55,52,'blue'],[55,45,'white']]],
  ['v', `${rgbBlue} RG 6 w 15 20 m 76 74 95 20 v S`, [[54,44,'blue'],[54,33,'white']]],
  ['y', `${rgbBlue} RG 6 w 15 20 m 35 74 95 20 y S`, [[54,42,'blue'],[54,26,'white']]],
  ['h S', `${rgbBlue} RG 6 w ${sameTriangle} S`, [[38,41,'blue'],[50,30,'white']]],
  ['re', `${draw('14 25 70 40 re f','blue')} ${draw('100 16 -50 8 re f','green')}`, [[23,39,'blue'],[76,20,'green'],[98,40,'white']]],
  ['S s', `${rgbBlue} RG 5 w ${triangle} s`, [[36,36,'blue'],[56,31,'white']]],
  ['f', draw(donut + ' f','blue'), [[24,38,'blue'],[50,37,'blue']]],
  ['F', draw(donut + ' F','blue'), [[24,38,'blue'],[50,37,'blue']]],
  ['f*', draw(donut + ' f*','blue'), [[24,38,'blue'],[50,37,'white']]],
  ['B', combine('B'), [[24,38,'blue'],[50,37,'blue'],[13,38,'red']]],
  ['B*', combine('B*'), [[24,38,'blue'],[50,37,'white'],[13,38,'red']]],
  ['b', combine('b'), [[24,38,'blue'],[50,37,'blue'],[13,38,'red']]],
  ['b*', combine('b*'), [[24,38,'blue'],[50,37,'white'],[13,38,'red']]],
  ['n', `${rgbRed} rg 11 15 33 48 re n 58 15 33 48 re f ${rgbBlue} rg f 6 w S`,
    [[25,35,'white'],[72,35,'red'],[58,35,'red'],[56,35,'white']]],
  ['W S', `${rgbRed} RG 10 w 25 20 65 45 re W S ${draw('4 4 100 70 re f','green')}`,
    [[22,40,'red'],[33,40,'green'],[16,40,'white'],[92,40,'red']]],
  ['W* n', `${donut} W* n ${draw('5 5 100 68 re f','green')}`,
    [[24,38,'green'],[55,39,'white'],[8,39,'white']]],
  ['CS SC cs sc', '/DeviceRGB CS 0.75 0.16 0.18 SC 6 w 18 15 m 92 15 l S /DeviceRGB cs 0.16 0.32 0.72 sc 20 35 65 30 re f',
    [[55,16,'red'],[50,46,'blue']]],
  ['G g RG rg', '0.5 G 7 w 14 12 m 92 12 l S 0.25 g 16 25 30 33 re f 0.75 0.16 0.18 RG 59 21 m 93 21 l S 0.16 0.32 0.72 rg 61 38 30 20 re f',
    [[36,12,[128,128,128]],[30,45,[64,64,64]],[73,21,'red'],[74,45,'blue']]],
  ['K k', '1 0 0 0 K 9 w 15 18 m 97 18 l S 0 1 0 0 k 20 35 65 35 re f', [[40,18,'cyan'],[50,52,'magenta']]],
  ['SCN scn', '/Pattern CS /Tile SCN 10 w 12 15 m 102 15 l S /Pattern cs /Tile scn 12 31 90 35 re f',
    [[15,15,'blue'],[21,15,'white'],[15,39,'blue'],[21,39,'white']]],
  ['sh', '20 15 75 52 re W n /Ramp sh', [[25,34,'blue-gradient'],[90,34,'red-gradient'],[12,34,'white']]],
  ['BI ID EI', Buffer.concat([Buffer.from('q 80 0 0 30 15 24 cm BI /W 8 /H 1 /BPC 8 /CS /G ID\n'),
    Buffer.from([20,32,69,73,32,200,220,245]),Buffer.from('\nEI Q')]), [[20,33,[20,20,20]],[70,33,[200,200,200]],[91,33,[245,245,245]]]],
  ['Do scopes', `q 1 0 0 1 13 11 cm /Panel Do Q q 1 0 0 1 63 11 cm /Panel Do Q q 1 0 0 1 83 54 cm /Patch Do Q /Legacy Do`,
    [[19,22,'green'],[70,22,'green'],[89,60,'red'],[54,45,'white']]],
  ['MP DP BMC BDC EMC', `/Point MP /Point /Metrics DP /Span BMC ${draw('16 24 33 31 re f','blue')} EMC /Span << /MCID 17 /Lang (en) >> BDC ${draw('62 24 33 31 re f','green')} EMC`,
    [[29,41,'blue'],[79,41,'green']]],
  ['BX and EX', `BX 48 /Future 7 TidalPaint BX 91 FutureNested EX 2 ReportState EX ${draw('22 22 72 42 re f','green')}`,
    [[41,41,'green']]],
];
export const atlasHeight = Math.ceil(graphics.length / columns) * cellHeight + 34;
export const graphicsProbes = graphics.map(([name, , pixels], index) => ({
  name,
  pixels: pixels.map(([x,y,value]) => [x + index % columns * cellWidth, y + (Math.ceil(graphics.length / columns) - 1 - Math.floor(index / columns)) * cellHeight + 28,value]),
}));

function expected(pixel, expected, tolerance) {
  const [r,g,b,a] = pixel;
  if (expected === 'blue-gradient') return a > 250 && b - r > 95;
  if (expected === 'red-gradient') return a > 250 && r - b > 100;
  if (expected === 'cyan') return a > 250 && r < 70 && g > 135 && b > 145;
  if (expected === 'magenta') return a > 250 && r > 180 && g < 90 && b > 100;
  const target = Array.isArray(expected) ? expected : expectedColors[expected];
  return a > 250 && target.every((component,index) => Math.abs(component-pixel[index]) <= tolerance);
}
export function assertGraphicsAtlasPixels(sample, label, tolerance = 10) {
  const misses = [];
  for (const { name,pixels } of graphicsProbes) for (const [x,y,expect] of pixels) {
    const pixel = sample(x,atlasHeight - y);
    if (!expected(pixel,expect,tolerance)) misses.push({name,x,y,expect,pixel});
  }
  assert.deepEqual(misses,[],label);
}

const bytes = value => Buffer.isBuffer(value) ? value : Buffer.from(value, 'latin1');
function stream(dictionary, content) {
  const payload = bytes(content);
  return Buffer.concat([bytes(`<< ${dictionary} /Length ${payload.length} >>\nstream\n`), payload, bytes('\nendstream')]);
}
function pdf(objects) {
  const header = bytes('%PDF-1.7\n%\xE2\xE3\xCF\xD3\n');
  const output = [header];
  const offsets = [0];
  let length = header.length;
  for (const [index,object] of objects.entries()) {
    offsets.push(length);
    const indirect = Buffer.concat([bytes(`${index + 1} 0 obj\n`),bytes(object),bytes('\nendobj\n')]);
    output.push(indirect);
    length += indirect.length;
  }
  const entries = ['0000000000 65535 f ', ...offsets.slice(1).map(offset=>String(offset).padStart(10,'0') + ' 00000 n ')];
  output.push(bytes(`xref\n0 ${offsets.length}\n${entries.join('\n')}\ntrailer\n<< /Size ${offsets.length} /Root 1 0 R >>\nstartxref\n${length}\n%%EOF\n`));
  return Buffer.concat(output);
}
export function graphicsAtlasBytes() {
  const content = [bytes(`1 1 1 rg 0 0 ${atlasWidth} ${atlasHeight} re f\n0 g BT /F1 16 Tf 18 15 Td (Native graphics operator atlas) Tj ET\n`)];
  for (const [index,[name,operations]] of graphics.entries()) {
    const x = index % columns * cellWidth;
    const y = (Math.ceil(graphics.length / columns) - 1 - Math.floor(index / columns)) * cellHeight + 28;
    content.push(bytes(`q 1 0 0 1 ${x} ${y} cm 0 g BT /F1 8 Tf 9 83 Td (${name}) Tj ET\n`),bytes(operations),bytes('\nQ\n'));
  }
  return pdf([
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
    `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${atlasWidth} ${atlasHeight}] /Resources << /Font << /F1 5 0 R >> /XObject << /Panel 6 0 R /Patch 8 0 R /Legacy 9 0 R >> /ExtGState << /Half 10 0 R >> /Pattern << /Tile 11 0 R >> /Shading << /Ramp 12 0 R >> /Properties << /Metrics << /MCID 4 /Lang (en-US) >> >> >> /Contents 4 0 R >>`,
    stream('',Buffer.concat(content)),
    '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>',
    stream('/Type /XObject /Subtype /Form /FormType 1 /BBox [0 0 39 42] /Matrix [1 0 0 1 2 4] /Resources << /XObject << /Patch 7 0 R >> >>','q 1 0 0 1 2 3 cm /Patch Do Q'),
    stream('/Type /XObject /Subtype /Form /FormType 1 /BBox [0 0 34 30] /Matrix [1 0 0 1 0 2] /Resources << >>',draw('0 0 40 33 re f','green')),
    stream('/Type /XObject /Subtype /Form /FormType 1 /BBox [0 0 17 15] /Resources << >>',draw('0 0 17 15 re f','red')),
    stream('/Type /XObject /Subtype /PS','% native PostScript compatibility payload\n'),
    '<< /Type /ExtGState /ca .5 /CA .7 /BM /Normal >>',
    stream('/Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 24 24] /XStep 24 /YStep 24 /Resources << >>',draw('0 0 17 24 re f','blue')),
    '<< /ShadingType 2 /ColorSpace /DeviceRGB /Coords [20 15 95 15] /Function << /FunctionType 2 /Domain [0 1] /C0 [0.16 0.32 0.72] /C1 [0.75 0.16 0.18] /N 1 >> /Extend [true true] >>',
  ]);
}
export function graphicsDiagnosticBytes() {
  return pdf([
    '<< /Type /Catalog /Pages 2 0 R >>', '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
    '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 180 125] /Resources << >> /Contents [4 0 R 5 0 R] >>',
    stream('', '/Bogus w\n1 0 cm\nBX\n'), stream('', '41 KeelCompat\nEX\n19 KeelOutside\n0 0 1 rg 16 16 65 55 re f\n'),
  ]);
}
if (resolve(process.argv[1] ?? '') === fileURLToPath(import.meta.url)) {
  const output = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
  const main = join(output,graphicsFixture);
  mkdirSync(dirname(main),{recursive:true});
  writeFileSync(main, graphicsAtlasBytes());
  writeFileSync(join(output,graphicsDiagnosticFixture),graphicsDiagnosticBytes());
}
