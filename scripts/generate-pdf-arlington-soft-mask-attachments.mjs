import {createHash} from 'node:crypto';
import {mkdirSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {deflateSync} from 'node:zlib';

const output=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf/arlington-soft-mask-attachments');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const writer=join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime/document/pdfIncrementalUpdate.js');
const {writePdfWithFullCrossReference}=await import(pathToFileURL(writer).href);
const name=value=>({kind:'name',value});
const dict=entries=>({kind:'dict',entries});
const sha=data=>createHash('sha256').update(data).digest('hex');
const byte=value=>Math.round(value);
const width=32,height=8;
const background=[57,89,126];
const matte=[.1,.3,.55];
const subject=[203,94,42];
const alphaProfile=[32,96,160,224];
const authorNote='Synthetic detector calibration. Each 8-column strip adds 64 opacity levels.\n';
const date='D:20261203000000Z';
const metadataTitle='Four-level detector transparency';
const attachedName='detector-calibration-note.txt';
const mask=new Uint8Array(width*height).map((_,offset)=>alphaProfile[Math.floor(offset%width/8)]);
const predicted=Buffer.from(mask.map((value,offset)=>offset%width===0?value:(value-mask[offset-1]+256)%256));
const stored=deflateSync(predicted);
const imageData=Buffer.from(Array.from(mask,makeRgb).flat());

function makeRgb(opacity) {
    const alpha=opacity/255;
    return subject.map((value,channel)=>byte(value*alpha+matte[channel]*255*(1-alpha)));
}

function makePdf(version,external) {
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
    const resourceFile=(filename,data,type,related=false)=>{
        const payload=stream(data,{Type:name('EmbeddedFile'),Subtype:name(type),Params:dict({Size:data.length,ModDate:date})});
        return add(dict({Type:name('Filespec'),F:filename,UF:filename,EF:dict({F:payload,UF:payload}),
            ...(related?{AFRelationship:name('Supplement'),Desc:'Detector opacity calibration note'}:{})}));
    };
    const packet=Buffer.from(
        '<?xpacket begin="\uFEFF" id="W5M0MpCehiHzreSzNTczkc9d"?>\n'+
        '<x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">'+
        '<rdf:Description rdf:about="" xmlns:dc="http://purl.org/dc/elements/1.1/">'+
        '<dc:title><rdf:Alt><rdf:li xml:lang="x-default">'+metadataTitle+'</rdf:li></rdf:Alt></dc:title>'+
        '<dc:description><rdf:Alt><rdf:li xml:lang="x-default">Calibrated alpha for detector color strips.</rdf:li></rdf:Alt></dc:description>'+
        '</rdf:Description></rdf:RDF></x:xmpmeta>\n<?xpacket end="w"?>','utf8');
    const metadata=stream(packet,{Type:name('Metadata'),Subtype:name('XML')});
    const alphaSource=external?resourceFile('detector-alpha.flate',stored,'application/octet-stream'):undefined;
    const note=version==='2.0'?resourceFile(attachedName,Buffer.from(authorNote),'text/plain',true):undefined;
    const properties={Type:name('XObject'),Subtype:name('Image'),Width:width,Height:height,BitsPerComponent:8,Interpolate:false};
    const filter=[name('FlateDecode')],decode=[dict({Predictor:2,Colors:1,BitsPerComponent:8,Columns:width})];
    const calibration=stream(external?'':stored,{
        ...properties,ColorSpace:name('DeviceGray'),Matte:matte,Metadata:metadata,
        ...(version==='2.0'?{AF:[note],DL:mask.length}:{}),
        ...(external?{F:alphaSource,FFilter:filter,FDecodeParms:decode}:{Filter:filter,DecodeParms:decode}),
    });
    const photo=stream(deflateSync(imageData),{...properties,ColorSpace:name('DeviceRGB'),Filter:name('FlateDecode'),SMask:calibration});
    const panelColor=background.map(value=>value/255).join(' ');
    const paint=`1 g 0 0 348 160 re f .12 .2 .27 rg BT /F 16 Tf 18 135 Td (Detector opacity calibration) Tj ET
${panelColor} rg 16 31 316 87 re f
q 304 0 0 75 22 37 cm /Detector Do Q
.12 .2 .27 rg BT /F 11 Tf 22 14 Td (32, 96, 160 and 224 opacity levels) Tj ET\n`;
    set(catalog,dict({Type:name('Catalog'),Pages:pages}));
    set(pages,dict({Type:name('Pages'),Count:1,Kids:[page]}));
    set(page,dict({Type:name('Page'),Parent:pages,MediaBox:[0,0,348,160],Contents:stream(paint),
        Resources:dict({Font:dict({F:font}),XObject:dict({Detector:photo})})}));
    const title='Detector opacity calibration '+version+(external?' self-contained':' inline');
    const info=add(dict({Title:title,Creator:'mokrew test1'}));
    const id={kind:'hex-bytes',data:Buffer.from(sha(title).slice(0,32),'hex')};
    const bytes=writePdfWithFullCrossReference(objects,{Root:catalog,Info:info,ID:[id,id]},version);
    const filename='pdf'+version.replace('.','')+'-detector-mask-'+(external?'embedded-file':'inline')+'.pdf';
    writeFileSync(join(output,filename),bytes);
    return {filename,sha256:sha(bytes),version,external,alphaSha256:sha(mask),storedSha256:sha(stored),metadataSha256:sha(packet),
        metadataTitle,subject,background,alphaProfile,width,height,matte,...(note?{attachedName,noteSha256:sha(authorNote)}:{})};
}

mkdirSync(output,{recursive:true});
const manifest=[makePdf('1.4',false),makePdf('2.0',false),makePdf('2.0',true)];
writeFileSync(join(output,'manifest.json'),JSON.stringify(manifest,null,2)+'\n');
