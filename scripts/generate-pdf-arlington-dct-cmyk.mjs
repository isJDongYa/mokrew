import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {createHash} from 'node:crypto';
import {mkdirSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {deflateSync} from 'node:zlib';

const output=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf/arlington-dct-cmyk');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const reference=process.env.MOKREW_CMYK_JPEG_WITNESS;
assert.ok(reference,'Set MOKREW_CMYK_JPEG_WITNESS to the compiled libjpeg-turbo witness program');
const path=join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime/document/pdfIncrementalUpdate.js');
const {writePdfWithFullCrossReference}=await import(pathToFileURL(path).href);
const name=value=>({kind:'name',value});
const dict=entries=>({kind:'dict',entries});
const sha=data=>createHash('sha256').update(data).digest('hex');
const side=32;
const rgb=[53,72,99];
const items=[
    {id:'Raw',label:'CMYK 0',cmyk:true,parameter:0},
    {id:'Default',label:'CMYK default',cmyk:true},
    {id:'AdobeRaw',label:'Adobe 0 over 1',cmyk:true,adobe:0,parameter:1},
    {id:'Ycck',label:'YCCK 1',cmyk:false,parameter:1},
    {id:'AdobeYcck',label:'Adobe 2 over 0',cmyk:false,adobe:2,parameter:0},
];

const objects=[];
const add=value=>{
    const ref={kind:'ref',objectNumber:objects.length+1,generationNumber:0};
    objects.push({ref,value});
    return ref;
};
const set=(ref,value)=>{objects[ref.objectNumber-1].value=value;};
const stream=(data,entries={})=>add({kind:'stream',dict:dict(entries),data:Buffer.from(data)});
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
const bytes=writePdfWithFullCrossReference(objects,{Root:catalog,Info:info,ID:[id,id]},'2.0');
const filename='pdf20-dct-cmyk-ycck-color-chart.pdf';
mkdirSync(output,{recursive:true});
writeFileSync(join(output,filename),bytes);
writeFileSync(join(output,'manifest.json'),JSON.stringify({filename,version:'2.0',sha256:sha(bytes),
    background:rgb,records,reference:'https://github.com/libjpeg-turbo/libjpeg-turbo/tree/3.1.4',
    standard:'ISO 32000-2:2020 §7.4.8, Table 13'},null,2)+'\n');
