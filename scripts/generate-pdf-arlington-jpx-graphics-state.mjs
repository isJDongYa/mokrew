import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {createHash} from 'node:crypto';
import {mkdirSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';

const output=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf/arlington-jpx-graphics-state');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const runtime=join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const {writePdfWithFullCrossReference}=await import(pathToFileURL(join(runtime,'document/pdfIncrementalUpdate.js')).href);
const python=process.env.MOKREW_PYTHON??'python3';
const name=value=>({kind:'name',value});
const dict=entries=>({kind:'dict',entries});
const sha=buffer=>createHash('sha256').update(buffer).digest('hex');

// Lossless 4-component JPEG 2000, encoded by OpenJPEG through Pillow. The
// straight and premultiplied fixtures each declare the corresponding CDEF type.
const createJpeg2000=premultiplied=>execFileSync(python,['-c',`
import io, struct, sys
from PIL import Image
premultiplied = int(sys.argv[1]) != 0
image = Image.new('RGBA', (72, 54))
colors = [(224,64,32),(45,185,226)]
def sample(x,y):
    color=colors[int(y >= 27)]
    alpha=(0,85,170,255)[x//18]
    return tuple(round(value*alpha/255) for value in color) + (alpha,) if premultiplied else color + (alpha,)
image.putdata([sample(x,y) for y in range(54) for x in range(72)])
output=io.BytesIO()
image.save(output,'JPEG2000',irreversible=False)
result=bytearray(output.getvalue())
if premultiplied:
    box=result.index(b'cdef')+4
    for offset in range(box+2,box+2+struct.unpack_from('>H',result,box)[0]*6,6):
        channel, type, association=struct.unpack_from('>3H',result,offset)
        if type == 1 and association == 0:
            struct.pack_into('>H',result,offset+2,2)
    assert Image.open(io.BytesIO(result)).size == image.size
else:
    assert Image.open(io.BytesIO(result)).tobytes() == image.tobytes()
sys.stdout.buffer.write(result)
`,String(premultiplied)],{maxBuffer:1024*1024});

function document(version,title,create) {
    const objects=[];
    const add=value=>{
        const ref={kind:'ref',objectNumber:objects.length+1,generationNumber:0};
        objects.push({ref,value});
        return ref;
    };
    const assign=(ref,value)=>{objects[ref.objectNumber-1].value=value;};
    const stream=(data,entries={})=>add({kind:'stream',dict:dict(entries),data:Buffer.from(data)});
    const catalog=add(null), pages=add(null), page=add(null);
    const descriptor=add(dict({Type:name('FontDescriptor'),FontName:name('Courier'),FontBBox:[-23,-250,715,805],
        Flags:33,ItalicAngle:0,Ascent:629,Descent:-157,CapHeight:562,StemV:51}));
    const font=add(dict({Type:name('Font'),Subtype:name('Type1'),BaseFont:name('Courier'),Encoding:name('WinAnsiEncoding'),
        FontDescriptor:descriptor,FirstChar:32,LastChar:126,Widths:Array(95).fill(600)}));
    const {mediaBox,contents,resources,manifest}=create({add,stream,font});
    assign(catalog,dict({Type:name('Catalog'),Pages:pages}));
    assign(pages,dict({Type:name('Pages'),Count:1,Kids:[page]}));
    assign(page,dict({Type:name('Page'),Parent:pages,MediaBox:mediaBox,Contents:contents,Resources:dict(resources)}));
    const info=add(dict({Title:title,Creator:'mokrew test1',CreationDate:'D:20261203000000Z'}));
    const id={kind:'hex-bytes',data:Buffer.from(sha(title).slice(0,32),'hex')};
    const bytes=writePdfWithFullCrossReference(objects,{Root:catalog,Info:info,ID:[id,id]},version);
    return {bytes,manifest:{version,sha256:sha(bytes),...manifest}};
}

const jpx0=createJpeg2000(0), jpx2=createJpeg2000(1);
assert.notEqual(sha(jpx0),sha(jpx2));
const imageSource='https://pdf-issues.pdfa.org/32000-2-2020/clause08.html';
const imageOptions={Type:name('XObject'),Subtype:name('Image'),Filter:name('JPXDecode'),Width:72,Height:54,Interpolate:false};
const labels=['Ignore alpha','Straight alpha','Premultiplied'];
const words=(text,x,y,size=13)=>`BT /Label ${size} Tf ${x} ${y} Td (${text}) Tj ET\n`;
function swatches(version) {
    return document(version,'Raster opacity swatches '+version,({stream,font})=>{
        const xObjects=Object.fromEntries([0,1,2].map(mode=>{
            const bytes=mode===2 ? jpx2 : jpx0;
            const keys={...imageOptions,SMaskInData:mode,...(mode===0 ? {BitsPerComponent:1,Decode:[1,0,1,0,1,0]} : {})};
            return [`Alpha${mode}`,stream(bytes,keys)];
        }));
        const content='.97 .98 .99 rg 0 0 446 186 re f .17 .26 .34 rg '+words('Raster opacity swatches',19,154,18)+
            labels.map((label,index)=>{
                const x=20+142*index;
                return `.2 .333333 .466667 rg ${x} 36 120 90 re f\nq 120 0 0 90 ${x} 36 cm /Alpha${index} Do Q\n.17 .26 .34 rg `+words(label,x,17,11);
            }).join('');
        return {mediaBox:[0,0,446,186],contents:stream(content),resources:{Font:dict({Label:font}),XObject:dict(xObjects)},
            manifest:{source:imageSource,straightSha256:sha(jpx0),premultipliedSha256:sha(jpx2)}};
    });
}

const graphics=document('2.0','Survey drawing ribbon marks',({add,stream,font})=>{
    const dashed=add(dict({Type:name('ExtGState'),Font:[font,19],D:[[12,8],3],FL:18,LW:4,LC:0}));
    const smaller=add(dict({Type:name('ExtGState'),Font:[font,9]}));
    const prepare=stream('1 g 0 0 390 224 re f .13 .27 .38 rg .13 .27 .38 RG /Ribbon gs\n');
    const content='BT 25 189 Td (Survey boundary) Tj ET\n'+
        'q /Footnote gs BT 25 167 Td (Fine scale) Tj ET Q\n'+
        'BT 25 143 Td (Ribbon restored) Tj ET\n'+
        'BT /Label 10 Tf 25 121 Td (Separate direct text font) Tj ET\n'+
        '25 95 m 360 95 l S\n25 42 m 112 99 264 5 360 61 c S\n';
    return {mediaBox:[0,0,390,224],contents:[prepare,stream(content)],resources:{Font:dict({Label:font}),ExtGState:dict({Ribbon:dashed,Footnote:smaller})},
        manifest:{source:'https://pdf-issues.pdfa.org/32000-2-2020/clause08.html',expectedDash:[12,8],phase:3,flatness:18}};
});

mkdirSync(output,{recursive:true});
const manifest=[['pdf15-jpx-opacity-swatches.pdf',swatches('1.5')],['pdf20-jpx-opacity-swatches.pdf',swatches('2.0')],
    ['pdf20-extgstate-survey-ribbon.pdf',graphics]].map(([filename,{bytes,manifest}])=>{
    writeFileSync(join(output,filename),bytes);
    return {filename,...manifest};
});
writeFileSync(join(output,'manifest.json'),JSON.stringify(manifest,null,2)+'\n');
