import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {createHash} from 'node:crypto';
import {mkdirSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {deflateSync} from 'node:zlib';

const output=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf/arlington-dct-color-transform');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const writer=join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime/document/pdfIncrementalUpdate.js');
const {writePdfWithFullCrossReference}=await import(pathToFileURL(writer).href);
const ffmpeg=process.env.MOKREW_FFMPEG??'ffmpeg';
const name=value=>({kind:'name',value});
const dict=entries=>({kind:'dict',entries});
const sha=buffer=>createHash('sha256').update(buffer).digest('hex');
const samples=[[114,82,177],[153,163,87],[95,162,168],[174,105,106]];
const side=32;
const background=[64,96,128];

function encodeSwatches() {
    const planes=Buffer.alloc(3*side*side);
    for (let component=0;component<3;component++) {
        for (let y=0;y<side;y++) for (let x=0;x<side;x++) {
            const patch=2*Number(y>=side/2)+Number(x>=side/2);
            planes[component*side*side+y*side+x]=samples[patch][component];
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

const markerless=encodeSwatches();
function withAdobeMarker(transform) {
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
function document(version) {
    const objects=[];
    const add=value=>{
        const ref={kind:'ref',objectNumber:objects.length+1,generationNumber:0};
        objects.push({ref,value});
        return ref;
    };
    const assign=(ref,value)=>{objects[ref.objectNumber-1].value=value;};
    const stream=(data,entries={})=>add({kind:'stream',dict:dict(entries),data:Buffer.from(data)});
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
        const encoded=adobe===undefined?markerless:withAdobeMarker(adobe);
        const data=chained?deflateSync(encoded):encoded;
        const parameters=parameter===undefined?undefined:dict({ColorTransform:parameter});
        const filter=chained?[name('FlateDecode'),name('DCTDecode')]:name('DCTDecode');
        const decodeParms=chained?[null,parameters]:parameters;
        xObjects[id]=stream(data,{Type:name('XObject'),Subtype:name('Image'),Width:side,Height:side,BitsPerComponent:8,
            Filter:filter,ColorSpace:name('DeviceRGB'),...(version==='1.0'?{Name:name(id)}:{}),
            ...(decodeParms===undefined?{}:{DecodeParms:decodeParms})});
        paint+=`${background.map(value=>value/255).join(' ')} rg ${x} ${y} 88 88 re f\n`+
            `q 80 0 0 80 ${x+4} ${y+4} cm /${id} Do Q\n.12 .2 .27 rg `+labels(label,x,y-13);
        return {...item,x,y,jpegSha256:sha(encoded),streamSha256:sha(data),storedBytes:data.length};
    });
    assign(catalog,dict({Type:name('Catalog'),Pages:pages}));
    assign(pages,dict({Type:name('Pages'),Count:1,Kids:[page]}));
    assign(page,dict({Type:name('Page'),Parent:pages,MediaBox:[0,0,396,274],Contents:stream(paint),
        Resources:dict({Font:dict({Label:font}),XObject:dict(xObjects)})}));
    const title='JPEG color transform chart '+version;
    const info=add(dict({Title:title,Creator:'mokrew test1'}));
    const id={kind:'hex-bytes',data:Buffer.from(sha(title).slice(0,32),'hex')};
    const bytes=writePdfWithFullCrossReference(objects,{Root:catalog,Info:info,...(version==='2.0'?{ID:[id,id]}:{})},version);
    const filename='pdf'+version.replace('.','')+'-jpeg-color-chart.pdf';
    writeFileSync(join(output,filename),bytes);
    return {filename,version,sha256:sha(bytes),samples,background,swatches,
        source:'https://pdfa.org/resource/iso-32000-2/',normativeReference:'ISO 32000-2:2020, 7.4.8 and Table 13'};
}

mkdirSync(output,{recursive:true});
writeFileSync(join(output,'manifest.json'),JSON.stringify(['1.0','2.0'].map(document),null,2)+'\n');
