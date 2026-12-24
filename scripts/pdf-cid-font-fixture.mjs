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
import { readFileSync,writeFileSync } from 'node:fs';
import { join,resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

export const cidFixture = 'pdf-60-native-cid-vertical-and-cff-fonts.pdf';
export const width=535;
export const height=335;
const white=[255,255,255];
const black=[0,0,0];
const fmt=value=>Buffer.isBuffer(value)?value:Buffer.from(value,'latin1');
function stream(dict,value){
  const data=fmt(value);
  return Buffer.concat([fmt(`<< ${dict} /Length ${data.length} >>\nstream\n`),data,fmt('\nendstream')]);
}
function packagePdf(objects){
  const pieces=[fmt('%PDF-2.0\n%\xE2\xE3\xCF\xD3\n')];
  const offsets=[];
  let length=pieces[0].length;
  for(const [index,body] of objects.entries()){
    offsets.push(length);
    const object=Buffer.concat([fmt(`${index+1} 0 obj\n`),fmt(body),fmt('\nendobj\n')]);
    pieces.push(object);
    length+=object.length;
  }
  const xref=['0000000000 65535 f ',...offsets.map(offset=>String(offset).padStart(10,'0')+' 00000 n ')];
  pieces.push(fmt(`xref\n0 ${xref.length}\n${xref.join('\n')}\ntrailer\n<< /Size ${xref.length} /Root 1 0 R >>\nstartxref\n${length}\n%%EOF\n`));
  return Buffer.concat(pieces);
}
const system='/CIDSystemInfo << /Registry (Adobe) /Ordering (Identity) /Supplement 0 >>';
const spaces='3 begincodespacerange\n<00> <7F>\n<8100> <81FF>\n<8200> <82FF>\nendcodespacerange';
const cidCommands=spaces+'\n2 begincidchar\n<41> 100\n<8200> 103\nendcidchar\n1 begincidrange\n<8101> <8102> 101\nendcidrange';
const toUnicodeCommands=spaces+'\n1 beginbfchar\n<41> <03A9>\nendbfchar\n2 beginbfrange\n<8101> <8102> [<5B57> <D83DDE80>]\n<70> <72> <0061>\nendbfrange';
function cmap(name,mode,commands,isUnicode=false){
  return '/CIDInit /ProcSet findresource begin\n12 dict begin\nbegincmap\n'+system+' def\n'
    +'/CMapName /'+name+' def\n/CMapType '+(isUnicode?2:1)+' def\n/WMode '+mode+' def\n'
    +commands+'\nendcmap\nCMapName currentdict /CMap defineresource pop\nend\nend\n';
}
const label=(text,x,y)=>`q 0 g BT /Caption 8 Tf 1 0 0 1 ${x} ${y} Tm (${text}) Tj ET Q`;
const text=(font,size,x,y,contents)=>`0 g BT /${font} ${size} Tf 1 0 0 1 ${x} ${y} Tm ${contents} ET`;
const probes=[
  [39,261,black],[65,264,white],[60,258,black],[96,261,black],[112,258,black],
  [273,245,black],[276,201,white],[267,192,black],[275,137,black],[270,66,black],
  [441,242,black],[433,242,white],[470,237,black],
  [440,135,black],[430,134,white],[470,127,black],[461,131,white],
  [21,239,white],[306,110,white],
];
export const cidProbes=probes.map(([x,y,color])=>({x,y:height-y,color}));
export function assertCidPixels(sample,label,tolerance=14){
  const failures=cidProbes.flatMap(point=>{
    const actual=sample(point.x,point.y);
    return actual[3]===255 && point.color.every((channel,i)=>Math.abs(channel-actual[i])<=tolerance) ? [] : [{...point,actual}];
  });
  assert.deepEqual(failures,[],label);
}
export function buildCidFixture(fonts){
  const cidToGid=Buffer.alloc(208);
  for(const [cid,gid] of [[100,3],[101,2],[102,3],[103,2]]) cidToGid.writeUInt16BE(gid,2*cid);
  const commands=[
    '1 1 1 rg 0 0 535 335 re f',
    label('Horizontal Type 0 with mixed-width character codes',22,310),
    text('H',40,28,250,'<41810181028200> Tj'),
    label('Vertical Type 0 with different origins',201,310),
    text('V',50,276,268,'-2 Tc [<418101> 100 <8102>] TJ <8200> Tj'),
    label('OpenType CFF',420,310),
    text('OpenType',48,426,219,'(AB) Tj'),
    label('Raw CFF Type1C with Differences',405,170),
    text('TypeOne',48,425,111,'(AB) Tj'),
  ].join('\n');
  const fontResources='/Resources << /Font << /H 6 0 R /V 7 0 R /OpenType 15 0 R /TypeOne 18 0 R /Caption 5 0 R >> >>';
  const descriptor='/Type /FontDescriptor /Flags 32 /FontBBox [0 -200 600 800] /Ascent 800 /Descent -200 /CapHeight 650 /XHeight 510 /ItalicAngle 0 /StemV 70 /MissingWidth 599';
  const simple='/Type /Font /Subtype /Type1 /FirstChar 65 /LastChar 66 /Widths [600 600] /Encoding /WinAnsiEncoding';
  return packagePdf([
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
    `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${width} ${height}] ${fontResources} /Contents 4 0 R >>`,
    stream('',commands),
    '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>',
    '<< /Type /Font /Subtype /Type0 /BaseFont /CIDAAA+EchoAtlasFixture-Regular /Encoding 8 0 R /DescendantFonts [10 0 R] /ToUnicode 14 0 R >>',
    '<< /Type /Font /Subtype /Type0 /BaseFont /CIDAAA+EchoAtlasFixture-Regular /Encoding 9 0 R /DescendantFonts [10 0 R] /ToUnicode 14 0 R >>',
    stream('/Type /CMap /CMapName /EchoMixedHorizontal /WMode 0 '+system,cmap('EchoMixedHorizontal',0,cidCommands)),
    stream('/Type /CMap /CMapName /EchoMixedVertical /WMode 1 '+system,cmap('EchoMixedVertical',1,cidCommands)),
    '<< /Type /Font /Subtype /CIDFontType2 /BaseFont /CIDAAA+EchoAtlasFixture-Regular '+system
      +' /FontDescriptor 11 0 R /CIDToGIDMap 12 0 R /DW 600 /W [100 [650 750] 102 103 550] '
      +'/DW2 [930 -1300] /W2 [100 [-900 320 720 -1100 340 760] 102 102 -1100 300 800] >>',
    '<< '+descriptor+' /FontName /CIDAAA+EchoAtlasFixture-Regular /FontFile2 13 0 R >>',
    stream('',cidToGid),
    stream('/Length1 '+fonts.ttf.length,fonts.ttf),
    stream('',cmap('EchoUnicode',0,toUnicodeCommands,true)),
    '<< '+simple+' /BaseFont /CFFAAA+EchoCffFixture-Regular /FontDescriptor 16 0 R >>',
    '<< '+descriptor+' /FontName /CFFAAA+EchoCffFixture-Regular /FontFile3 17 0 R >>',
    stream('/Subtype /OpenType',fonts.otf),
    '<< '+simple.replace('/WinAnsiEncoding','<< /BaseEncoding /MacRomanEncoding /Differences [65 /B /A] >>')+' /BaseFont /CFFBBB+EchoCffFixture-Regular /FontDescriptor 19 0 R >>',
    '<< '+descriptor+' /FontName /CFFBBB+EchoCffFixture-Regular /FontFile3 20 0 R >>',
    stream('/Subtype /Type1C',fonts.cff),
  ]);
}
if(resolve(process.argv[1]??'')===fileURLToPath(import.meta.url)){
  const dir=process.argv[2];
  writeFileSync(join(resolve(process.argv[3]),cidFixture),buildCidFixture(Object.fromEntries(
    ['ttf','otf','cff'].map(type=>[type,readFileSync(join(dir,'synthetic.'+type))]))));
}
