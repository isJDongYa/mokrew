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
import { execFileSync } from 'node:child_process';
import { deflateSync } from 'node:zlib';
import { dict, modelFile, modelInputs, name } from './model-file.mjs';
import { sha } from './runtime.mjs';

const side = 32;
const ffmpeg = process.env.MOKREW_TEST_FFMPEG ?? 'ffmpeg';

const samples=[[114,82,177],[153,163,87],[95,162,168],[174,105,106]];
const background=[64,96,128];

function encodeSwatches(patches) {
  const planes=Buffer.alloc(3*side*side);
  for (let component=0;component<3;component++) {
    for (let y=0;y<side;y++) for (let x=0;x<side;x++) {
      const patch=2*Number(y>=side/2)+Number(x>=side/2);
      planes[component*side*side+y*side+x]=patches[patch][component];
    }
  }
  const jpeg=execFileSync(ffmpeg,['-hide_banner','-loglevel','error','-f','rawvideo','-pixel_format','yuvj444p',
    '-video_size',side+'x'+side,'-i','pipe:0','-frames:v','1','-c:v','mjpeg','-threads','1','-q:v','1',
    '-pix_fmt','yuvj444p','-f','mjpeg','pipe:1'],{input:planes,maxBuffer:1024*1024});
  assert.equal(jpeg.readUInt16BE(0),0xffd8);
  const parts=[jpeg.subarray(0,2)];
  let start=2;
  while (start<jpeg.length) {
    assert.equal(jpeg[start],0xff);
    const marker=jpeg[start+1];
    if (marker===0xda) return Buffer.concat([...parts,jpeg.subarray(start)]);
    const end=start+2+jpeg.readUInt16BE(start+2);
    if (!(marker>=0xe0&&marker<=0xef)&&marker!==0xfe) parts.push(jpeg.subarray(start,end));
    start=end;
  }
  throw new Error('FFmpeg JPEG lacks the start-of-scan segment');
}

function withAdobeMarker(markerless, transform) {
  const marker=Buffer.from('ffee000e41646f626500640000000000','hex');
  marker[15]=transform;
  return Buffer.concat([markerless.subarray(0,2),marker,markerless.subarray(2)]);
}

const cases=[
  {id:'Raw',label:'Dictionary 0',parameter:0,expected:0},
  {id:'Converted',label:'Dictionary 1',parameter:1,expected:1},
  {id:'Default',label:'Default 1',expected:1},
  {id:'AdobeRgb',label:'Adobe 0 over 1',parameter:1,adobe:0,expected:0},
  {id:'AdobeYcc',label:'Adobe 1 over 0',parameter:0,adobe:1,expected:1},
  {id:'FilterArray',label:'Chained 0',parameter:0,expected:0,chained:true},
];
export function rgbCharts(version, patches = {}) {
  const markerless=encodeSwatches(samples);
  const { add, replace: assign, stream, finish } = modelFile();
  const catalog=add(null),pages=add(null),page=add(null);
  const descriptor=add(dict({Type:name('FontDescriptor'),FontName:name('Courier'),FontBBox:[-23,-250,715,805],
    Flags:33,ItalicAngle:0,Ascent:629,Descent:-157,CapHeight:562,StemV:51}));
  const font=add(dict({Type:name('Font'),Subtype:name('Type1'),BaseFont:name('Courier'),Encoding:name('WinAnsiEncoding'),
    FontDescriptor:descriptor,FirstChar:32,LastChar:126,Widths:Array(95).fill(600),
    ...(version==='1.0'?{Name:name('Label')}:{})}));
  const labels=(text,x,y,size=11)=>`BT /Label ${size} Tf ${x} ${y} Td (${text}) Tj ET\n`;
  const xObjects={};
  let paint='1 g 0 0 396 274 re f .12 .2 .27 rg '+labels('JPEG color transform chart',16,249,17);
  const swatches=cases.filter(item=>version!=='1.0'||!item.chained).map((item,index)=>{
    const {id,label,parameter,adobe,chained}=item;
    const x=22+132*(index%3);
    const y=138-114*Math.floor(index/3);
    const plain = patches[id] ? encodeSwatches(patches[id]) : markerless;
    const encoded = adobe === undefined ? plain : withAdobeMarker(plain, adobe);
    const data=chained?deflateSync(encoded):encoded;
    const parameters=parameter===undefined?undefined:dict({ColorTransform:parameter});
    const filter=chained?[name('FlateDecode'),name('DCTDecode')]:name('DCTDecode');
    const decodeParms=chained?[null,parameters]:parameters;
    xObjects[id]=stream(data,{Type:name('XObject'),Subtype:name('Image'),Width:side,Height:side,BitsPerComponent:8,
      Filter:filter,ColorSpace:name('DeviceRGB'),...(version==='1.0'?{Name:name(id)}:{}),
      ...(decodeParms===undefined?{}:{DecodeParms:decodeParms})});
    paint+=`${background.map(value=>value/255).join(' ')} rg ${x} ${y} 88 88 re f\n`+
      `q 80 0 0 80 ${x+4} ${y+4} cm /${id} Do Q\n.12 .2 .27 rg `+labels(label,x,y-13);
    return {...item,x,y,...(patches[id] ? { samples: patches[id] } : {}),jpegSha256:sha(encoded),streamSha256:sha(data),storedBytes:data.length};
  });
  assign(catalog,dict({Type:name('Catalog'),Pages:pages}));
  assign(pages,dict({Type:name('Pages'),Count:1,Kids:[page]}));
  assign(page,dict({Type:name('Page'),Parent:pages,MediaBox:[0,0,396,274],Contents:stream(paint),
    Resources:dict({Font:dict({Label:font}),XObject:dict(xObjects)})}));
  const title='JPEG color transform chart '+version;
  const info=add(dict({Title:title,Creator:'mokrew test1'}));
  const id={kind:'hex-bytes',data:Buffer.from(sha(title).slice(0,32),'hex')};
  const bytes=finish(catalog, info, version==='2.0' ? id : undefined, version);
  const filename='pdf'+version.replace('.','')+'-jpeg-color-chart.pdf';
  return modelInputs('arlington-dct-color-transform', bytes, {filename,version,sha256:sha(bytes),samples,background,swatches,
    source:'https://pdfa.org/resource/iso-32000-2/',normativeReference:'ISO 32000-2:2020, 7.4.8 and Table 13'});
}

export function cmykCharts(reference) {
  const rgb=[53,72,99];
  const items=[
    {id:'Raw',label:'CMYK 0',cmyk:true,parameter:0},
    {id:'Default',label:'CMYK default',cmyk:true},
    {id:'AdobeRaw',label:'Adobe 0 over 1',cmyk:true,adobe:0,parameter:1},
    {id:'Ycck',label:'YCCK 1',cmyk:false,parameter:1},
    {id:'AdobeYcck',label:'Adobe 2 over 0',cmyk:false,adobe:2,parameter:0},
  ];

  const { add, replace: set, stream, finish } = modelFile();
  const catalog=add(null),pages=add(null),page=add(null);
  const descriptor=add(dict({Type:name('FontDescriptor'),FontName:name('Courier'),FontBBox:[-23,-250,715,805],
    Flags:33,ItalicAngle:0,Ascent:629,Descent:-157,CapHeight:562,StemV:51}));
  const font=add(dict({Type:name('Font'),Subtype:name('Type1'),BaseFont:name('Courier'),Encoding:name('WinAnsiEncoding'),
    FontDescriptor:descriptor,FirstChar:32,LastChar:126,Widths:Array(95).fill(600)}));
  const text=(label,x,y,size=10)=>`BT /Label ${size} Tf ${x} ${y} Td (${label}) Tj ET\n`;
  const xObjects={};
  const image={Type:name('XObject'),Subtype:name('Image'),Width:side,Height:side,BitsPerComponent:8,
    ColorSpace:name('DeviceCMYK')};
  const mediaBox=[0,0,654,267];
  const paint=['1 g 0 0 654 267 re f .12 .20 .27 rg '+text('Four-component JPEG color chart',19,242,17)+
    text('Encoded JPEG',19,219)+text('Libjpeg decoded CMYK controls',19,110)];
  const records=items.map((item,index)=>{
    const transform=item.cmyk?'0':'1';
    const x=22+128*index;
    const jpegY=140,controlY=25;
    const encodeArgs=['encode',transform,item.adobe===undefined?'0':'1'];
    const jpeg=execFileSync(reference,encodeArgs);
    const decodeArgs=['decode',item.adobe===undefined?transform:'-1'];
    const decoded=execFileSync(reference,decodeArgs,{input:jpeg});
    assert.equal(decoded.length,side*side*4);
    assert.equal(jpeg.indexOf('Adobe'),item.adobe===undefined?-1:6);
    if (item.adobe!==undefined) assert.equal(jpeg[17],item.adobe);
    const {parameter,id,label}=item;
    const back=`${rgb.map(value=>value/255).join(' ')} rg`;
    xObjects[id]=stream(jpeg,{...image,Filter:name('DCTDecode'),
      ...(parameter===undefined?{}:{DecodeParms:dict({ColorTransform:parameter})})});
    xObjects[id+'Control']=stream(deflateSync(decoded),{...image,Filter:name('FlateDecode')});
    for (const [imageName,y] of [[id,jpegY],[id+'Control',controlY]]) {
      paint.push(`${back} ${x-4} ${y-4} 88 72 re f\nq 80 0 0 64 ${x} ${y} cm /${imageName} Do Q\n`);
    }
    paint.push('.12 .20 .27 rg '+text(label,x,jpegY-18));
    return {...item,x,jpegY,controlY,jpegSha256:sha(jpeg),rawSha256:sha(decoded)};
  });
  set(catalog,dict({Type:name('Catalog'),Pages:pages}));
  set(pages,dict({Type:name('Pages'),Count:1,Kids:[page]}));
  set(page,dict({Type:name('Page'),Parent:pages,MediaBox:mediaBox,Contents:paint.map(paintStream=>stream(paintStream)),
    Resources:dict({Font:dict({Label:font}),XObject:dict(xObjects)})}));
  const info=add(dict({Title:'Four-component JPEG color chart',Creator:'mokrew test1'}));
  const id={kind:'hex-bytes',data:Buffer.from(sha('Four-component JPEG color chart').slice(0,32),'hex')};
  const bytes=finish(catalog,info,id);
  const filename='pdf20-dct-cmyk-ycck-color-chart.pdf';
  return modelInputs('arlington-dct-cmyk', bytes, { filename, version: '2.0', sha256: sha(bytes),
    background: rgb, records, reference: 'libjpeg-turbo 3.1.4', standard: 'ISO 32000-2:2020 §7.4.8, Table 13' });
}
