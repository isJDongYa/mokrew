import assert from 'node:assert/strict';
import { execFileSync, spawn } from 'node:child_process';
import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, readFileSync, realpathSync, writeFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { basename, dirname, join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { deflateSync } from 'node:zlib';
import { createCanvas, DOMMatrix, Image, loadImage } from '@napi-rs/canvas';

const [action, fixtureArgument, proofArgument] = process.argv.slice(2);
const fixtures = resolve(fixtureArgument ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pdf/arlington-stream-families');
const proof = resolve(proofArgument ?? 'dist/test-results/pdf-arlington-stream-families');
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const engine = resolve(process.env.MOKREW_PDF_RUNTIME ?? join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime'));
const load = (dir,file) => import(pathToFileURL(join(dir,file)).href);
const { createPdfFile, writePdfWithFullCrossReference } = await load(engine,'document/pdfIncrementalUpdate.js');
const { parsePdfDocumentModel } = await load(engine,'document/pdfDocumentModel.js');
const { createPdf2DocumentSession } = await load(engine,'editing/pdfDocumentSession.js');
const { createPdfPreviewDocumentSource } = await load(engine,'pdfEngine.js');
const { parsePdfToUnicodeCMap } = await load(engine,'font/pdfToUnicodeCmap.js');
const { extractPdfCatalogResources, readPdfAuthoredThumbnail } = await load(engine,'document/pdfCatalogResources.js');
const { renderPdfPageToCanvas } = await load(join(tree,'node_modules/@mokrew/document/dist/canvas'),'pdfCanvasDevice.js');
const { decodePdfEmbeddedStreamData } = await load(engine,'filters/pdfEmbeddedStreamData.js');
const { create: runtimeFormat } = await load(resolve(engine,'../..'),'format.js');

const n = value => ({kind:'name',value});
const d = entries => ({kind:'dict',entries});
const ref = objectNumber => ({kind:'ref',objectNumber,generationNumber:0});
const b = value => Buffer.isBuffer(value) ? value : Buffer.from(value,'latin1');
const s = (data, entries = {}) => ({kind:'stream',dict:d(entries),data:b(data)});
const hex = data => ({kind:'hex-bytes',data:b(data)});
const sha = data => createHash('sha256').update(data).digest('hex');
const date = 'D:20261017140700Z';
const environmentBonds = { requireById:id=>({
    'mokrew.trait.environment.filesystem':{existsSync,readFileSync},
    'mokrew.trait.environment.module':{createRequire},
})[id] };
const browserRuntime = { window:{DOMException,DOMMatrix,Image}, document:{createElement:()=>createCanvas(1,1)} };
const files = [
    'pdf17-cmap-and-font-file-streams.pdf',
    'pdf17-type1-font-program-stream.pdf',
    'pdf20-external-stencil-and-thumbnail.pdf',
    'pdf17-icc-and-external-page-content.pdf',
    'pdf17-compressed-object-stream-files.pdf',
    'pdf17-cid-keyed-cff-font-file.pdf',
];

function bag(source) {
    const map = new Map(source ? [...source.objects.values()].map(({objectNumber,value})=>[objectNumber,value]) : []);
    let next = Math.max(0,...map.keys());
    return {
        map,
        add(value) { map.set(++next,value); return ref(next); },
        write(root,info,version) {
            const objects = [...map].map(([number,value])=>({ref:ref(number),value}));
            if (objects.every(({ref},index)=>ref.objectNumber===index+1)) return createPdfFile(objects,root,info,version);
            const id=hex(Buffer.from(sha(JSON.stringify(objects)).slice(0,32),'hex'));
            return writePdfWithFullCrossReference(objects,{Root:root,Info:info,ID:[id,id]},version);
        },
    };
}

function fileData(objects,label,contents,{related=false,encoded=true}={}) {
    const payload=objects.add(s(encoded ? deflateSync(b(contents)) : contents,{
        Type:n('EmbeddedFile'),
        ...(related ? {Subtype:n('text/plain')} : {}),
        ...(encoded ? {Filter:n('FlateDecode'),DecodeParms:d({Predictor:1})} : {}),
        Params:d({Size:b(contents).length,ModDate:date}),
    }));
    return objects.add(d({Type:n('Filespec'),F:label,UF:label,EF:d({F:payload,UF:payload}),
        ...(related ? {AFRelationship:n('Supplement'),Desc:'Field test record'} : {})}));
}

function storage(objects, data, entries, label, external) {
    const clear = b(data);
    const stored = deflateSync(clear);
    const params = d({Predictor:1});
    return external
        ? s('',{...entries, F:fileData(objects,label,stored),FFilter:[n('FlateDecode')],FDecodeParms:[params], DL:clear.length})
        : s(stored,{...entries,Filter:[n('FlateDecode')],DecodeParms:[params],DL:clear.length});
}

function metadata(objects,title,description) {
    return objects.add(s(Buffer.from(
        '<?xpacket begin="\uFEFF" id="W5M0MpCehiHzreSzNTczkc9d"?>\n'+
        '<x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">'+
        '<rdf:Description rdf:about="" xmlns:dc="http://purl.org/dc/elements/1.1/">'+
        '<dc:title><rdf:Alt><rdf:li xml:lang="x-default">'+title+'</rdf:li></rdf:Alt></dc:title>'+
        '<dc:description><rdf:Alt><rdf:li xml:lang="x-default">'+description+'</rdf:li></rdf:Alt></dc:description>'+
        '</rdf:Description></rdf:RDF></x:xmpmeta>\n<?xpacket end="w"?>','utf8'),{Type:n('Metadata'),Subtype:n('XML')}));
}

function cmap(name, mode, kind, lines, parent) {
    return [
        '/CIDInit /ProcSet findresource begin','12 dict begin','begincmap',
        ...(parent ? ['/'+parent+' usecmap'] : []),
        '/CIDSystemInfo << /Registry (Adobe) /Ordering (Identity) /Supplement 0 >> def',
        '/CMapName /'+name+' def','/CMapType '+kind+' def','/WMode '+mode+' def',
        ...lines,'endcmap','CMapName currentdict /CMap defineresource pop','end','end','',
    ].join('\n');
}
const csi=d({Registry:'Adobe',Ordering:'Identity',Supplement:0});
const spaces=['3 begincodespacerange','<00> <7F>','<8100> <81FF>','<8200> <82FF>','endcodespacerange'];

function fontAtlas(external) {
    const prior=parsePdfDocumentModel(readFileSync(join(dirname(fixtures),'pdf-60-native-cid-vertical-and-cff-fonts.pdf')));
    const objects=bag(prior);
    const info=objects.add(d({Title:'Embedded font and Unicode map atlas'}));
    for (const [number,label] of [[13,'Atlas TrueType'],[17,'Atlas OpenType CFF'],[20,'Atlas compact Type 1']]) {
        const v=prior.resolve(ref(number));
        const note=metadata(objects,label,'Synthetic glyphs for an optical calibration sheet.');
        const lengths=number===13 ? { Length1:v.data.length } : {};
        objects.map.set(number,storage(objects,v.data,{...v.dict.entries,...lengths,Metadata:note},label.toLowerCase().replaceAll(' ','-')+'.bin',external));
    }
    const horizontal='CalibrationHorizontal';
    const symbolMap='CalibrationUnicode';
    const hBase=objects.add(storage(objects,cmap('CalibrationHorizontalBase',0,1,[
        ...spaces,'1 begincidchar','<41> 100','endcidchar','1 begincidrange','<8101> <8102> 101','endcidrange',
    ]),{Type:n('CMap'),CMapName:n('CalibrationHorizontalBase'),CIDSystemInfo:csi,WMode:0},'cid-base.ps',external));
    objects.map.set(8,storage(objects,cmap(horizontal,0,1,['1 begincidchar','<8200> 103','endcidchar'],'CalibrationHorizontalBase'),
        {Type:n('CMap'),CMapName:n(horizontal),CIDSystemInfo:csi,WMode:0,UseCMap:hBase},'cid-delta.ps',external));
    const unicodeBase=objects.add(storage(objects,cmap('CalibrationUnicodeBase',0,2,[
        ...spaces,'2 beginbfchar','<41> <03A9>','<8102> <D83DDE80>','endbfchar',
        '1 beginbfrange','<70> <72> <0061>','endbfrange',
    ]),{Type:n('CMap'),CMapName:n('CalibrationUnicodeBase'),CIDSystemInfo:csi,WMode:0},'unicode-base.ps',external));
    objects.map.set(14,storage(objects,cmap(symbolMap,0,2,['1 beginbfchar','<8101> <5B57>','endbfchar'],'CalibrationUnicodeBase'),
        {Type:n('CMap'),CMapName:n(symbolMap),CIDSystemInfo:csi,WMode:0,UseCMap:unicodeBase},'unicode-delta.ps',external));
    return objects.write(prior.trailer.entries.Root,info,'1.7');
}

function type1(external) {
    const original=parsePdfDocumentModel(readFileSync(join(dirname(fixtures),'pdf-63-legacy-type1-outline-font.pdf')));
    const objects=bag(original);
    const font=original.resolve(ref(3));
    const note=metadata(objects,'DarkGarden Type 1','The unmodified font program embedded in the test1 Type 1 outline fixture.');
    objects.map.set(3,storage(objects,decodePdfEmbeddedStreamData(original.objects,font),
        {...font.dict.entries,Metadata:note},'darkgarden.pfa',external));
    return objects.write(original.trailer.entries.Root,original.trailer.entries.Info,'1.7');
}

function stencil(external) {
    const objects=bag();
    const catalog=objects.add(null), pages=objects.add(null), page=objects.add(null);
    const group=objects.add(d({Type:n('OCG'),Name:'Survey grid'}));
    const note=metadata(objects,'Survey stencil','A one-bit mask in the published grid layer.');
    const detail=fileData(objects,'grid.txt','Survey grid sequence 23\n',{related:true});
    const image={Type:n('XObject'),Subtype:n('Image'),Width:8,Height:4};
    const mask=objects.add(storage(objects,Buffer.from([0xcc,0xcc,0x33,0x33]),{
        ...image,ImageMask:true,BitsPerComponent:1,Decode:[1,0],Interpolate:false,
        Intent:n('RelativeColorimetric'),OC:group,Metadata:note,AF:[detail],StructParent:1,
    },'stencil.bit',external));
    const separate=objects.add(storage(objects,Buffer.from([0xf0,0xf0,0x0f,0x0f]),
        {...image,ImageMask:true,BitsPerComponent:1,Decode:[1,0],Interpolate:false,Intent:n('AbsoluteColorimetric')},'explicit.bit',external));
    const red=Buffer.from(Array.from({length:32},()=>[213,71,40]).flat());
    const colour=objects.add(storage(objects,red,{...image,ColorSpace:n('DeviceRGB'),BitsPerComponent:8,Mask:separate,AF:[detail],OC:group},'pixels.rgb',external));
    const thumb=objects.add(storage(objects,Buffer.from(Array.from({length:32},(_,i)=>i%8<4?[31,91,177]:[213,71,40]).flat()),
        {...image,ColorSpace:n('DeviceRGB'),BitsPerComponent:8,Decode:[0,1,0,1,0,1]},'thumbnail.rgb',external));
    const structure=objects.add(null);
    const doc=objects.add(null);
    const figure=objects.add(d({Type:n('StructElem'),S:n('Figure'),P:doc,Pg:page,Alt:'Two calibration grids in blue and red.',
        K:d({Type:n('OBJR'),Pg:page,Obj:mask})}));
    objects.map.set(doc.objectNumber,d({Type:n('StructElem'),S:n('Document'),P:structure,K:figure}));
    const parentTree=objects.add(d({Nums:[1,figure]}));
    objects.map.set(structure.objectNumber,d({Type:n('StructTreeRoot'),K:doc,ParentTree:parentTree,ParentTreeNextKey:2}));
    const content=objects.add(s([
        '1 g 0 0 360 160 re f',
        '.12 .36 .7 rg q 112 0 0 80 31 41 cm /Stencil Do Q',
        'q 112 0 0 80 203 41 cm /Masked Do Q',
        '.24 .31 .4 RG 1 w 31 41 112 80 re S 203 41 112 80 re S',
    ].join('\n')));
    objects.map.set(page.objectNumber,d({Type:n('Page'),Parent:pages,MediaBox:[0,0,360,160],Thumb:thumb,Contents:content,Tabs:n('S'),
        Resources:d({XObject:d({Stencil:mask,Masked:colour})})}));
    objects.map.set(pages.objectNumber,d({Type:n('Pages'),Count:1,Kids:[page]}));
    objects.map.set(catalog.objectNumber,d({Type:n('Catalog'),Pages:pages,Lang:'en-US',MarkInfo:d({Marked:true}),
        StructTreeRoot:structure,OCProperties:d({OCGs:[group],D:d({Order:[group],BaseState:n('ON')})})}));
    return objects.write(catalog,objects.add(d({Title:'Survey stencil and authored thumbnail'})),'2.0');
}

function colors(external) {
    const reference=parsePdfDocumentModel(readFileSync(join(dirname(fixtures),'pdf-58-native-icc-profile-and-rendering-intents.pdf')));
    const raw=reference.resolve(ref(6));
    assert.equal(raw.data.toString('ascii',36,40),'acsp');
    const objects=bag();
    const catalog=objects.add(null), pages=objects.add(null), page=objects.add(null);
    const note=metadata(objects,'Field colour transform','RGB calibration matrix and gamma tables.');
    const icc=objects.add(storage(objects,decodePdfEmbeddedStreamData(reference.objects,raw),
        {...raw.dict.entries,Metadata:note},'field.icc',external));
    const font=objects.add(d({Type:n('Font'),Subtype:n('Type1'),BaseFont:n('Helvetica'),Encoding:n('WinAnsiEncoding')}));
    const backdrop=objects.add(s('1 g 0 0 320 180 re f /Profile cs .24 .52 .8 sc 30 34 250 77 re f'));
    const label=objects.add(storage(objects,'q 0 g BT /F 15 Tf 1 0 0 1 32 139 Tm (Calibration baseline) Tj ET Q',
        {},'page-label.bin',external));
    objects.map.set(page.objectNumber,d({Type:n('Page'),Parent:pages,MediaBox:[0,0,320,180],Contents:[backdrop,label],
        Resources:d({Font:d({F:font}),ColorSpace:d({Profile:[n('ICCBased'),icc]})})}));
    objects.map.set(pages.objectNumber,d({Type:n('Pages'),Kids:[page],Count:1}));
    objects.map.set(catalog.objectNumber,d({Type:n('Catalog'),Pages:pages}));
    return objects.write(catalog,objects.add(d({Title:'Field colour and externally stored label'})),'1.7');
}
function compressedObjects(external) {
    const first='4 0 ';
    const second='10 0 ';
    const resources='<< /Font << /F 6 0 R >> /ExtGState << /Fade 10 0 R >> >>';
    const graphics='<< /Type /ExtGState /ca 0.30 >>';
    const storage=deflateSync(b(second+graphics));
    const stream=(dictionary,data)=>Buffer.concat([
        b('<< '+dictionary+' /Length '+b(data).length+' >>\nstream\n'),b(data),b('\nendstream'),
    ]);
    const bytes=[b('%PDF-1.7\n%\xE2\xE3\xCF\xD3\n')];
    const offsets=new Map();
    const xrefNumber=12, size=xrefNumber+1;
    let offset=bytes[0].length;
    function object(number,value) {
        offsets.set(number,offset);
        const part=Buffer.concat([b(number+' 0 obj\n'),b(value),b('\nendobj\n')]);
        bytes.push(part);
        offset+=part.length;
    }
    object(1,'<< /Type /Catalog /Pages 2 0 R >>');
    object(2,'<< /Type /Pages /Kids [3 0 R] /Count 1 >>');
    object(3,'<< /Type /Page /Parent 2 0 R /MediaBox [0 0 320 160] /Resources 4 0 R /Contents 5 0 R >>');
    object(5,stream('',[
        '1 g 0 0 320 160 re f',
        '0.1 0.3 0.6 rg 28 29 115 57 re f',
        'q /Fade gs 0.1 0.3 0.6 rg 168 29 115 57 re f Q',
        '0 g BT /F 14 Tf 1 0 0 1 27 119 Tm (Inherited compressed resources) Tj ET',
    ].join('\n')));
    object(6,'<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>');
    object(7,stream('/Type /ObjStm /N 1 /First '+first.length+' /DL '+(first+resources).length+
        ' /Filter /FlateDecode /DecodeParms << /Predictor 1 >>',deflateSync(b(first+resources))));
    const common='/Type /ObjStm /N 1 /First '+second.length+' /Extends 7 0 R /DL '+(second+graphics).length;
    object(8,external ? stream(common+' /F 9 0 R /FFilter /FlateDecode /FDecodeParms << /Predictor 1 >>','')
        : stream(common+' /Filter /FlateDecode /DecodeParms << /Predictor 1 >>',storage));
    if (external) {
        object(9,'<< /Type /Filespec /F (group.bin) /UF (group.bin) /EF << /F 11 0 R /UF 11 0 R >> >>');
        object(11,stream('/Type /EmbeddedFile /Params << /Size '+storage.length+' >>',storage));
    }
    offsets.set(xrefNumber,offset);
    const xref=Buffer.alloc(size*7);
    for (let index=0;index<size;index++) {
        const row=index*7;
        if (index===4 || index===10) {
            xref[row]=2;
            xref.writeUInt32BE(index===4?7:8,row+1);
        } else if (offsets.has(index)) {
            xref[row]=1;
            xref.writeUInt32BE(offsets.get(index),row+1);
        } else if (!index) xref.writeUInt16BE(65535,row+5);
    }
    const startxref=offset;
    object(xrefNumber,stream('/Type /XRef /Size '+size+' /Root 1 0 R /W [1 4 2] /DL '+xref.length+
        ' /Filter /FlateDecode /DecodeParms << /Predictor 1 >>',deflateSync(xref)));
    bytes.push(b('startxref\n'+startxref+'\n%%EOF\n'));
    return Buffer.concat(bytes);
}

function cidType0(external) {
    const objects=bag();
    const catalog=objects.add(null), pages=objects.add(null), page=objects.add(null);
    const face=n('EchoCalibrationCID-Regular');
    const note=metadata(objects,'Echo Calibration CID','Two purpose-built Type 2 charstrings for the PDF calibration certificate.');
    const program=readFileSync(join(fixtures,'calibration-cid.cff'));
    const file=objects.add(storage(objects,program,{Subtype:n('CIDFontType0C'),Metadata:note},'calibration-cid.cff',external));
    const descriptor=objects.add(d({Type:n('FontDescriptor'),FontName:face,Flags:4,FontBBox:[0,0,570,710],ItalicAngle:0,
        Ascent:710,Descent:0,CapHeight:710,StemV:100,FontFile3:file}));
    const subfont=objects.add(d({Type:n('Font'),Subtype:n('CIDFontType0'),BaseFont:face,CIDSystemInfo:csi,DW:650,FontDescriptor:descriptor}));
    const unicode=objects.add(s(cmap('CalibrationCIDText',0,2,['1 begincodespacerange','<0000> <FFFF>','endcodespacerange',
        '2 beginbfchar','<0064> <0058>','<0065> <0059>','endbfchar'])));
    const faceRef=objects.add(d({Type:n('Font'),Subtype:n('Type0'),BaseFont:face,Encoding:n('Identity-H'),
        DescendantFonts:[subfont],ToUnicode:unicode}));
    const content=objects.add(s('1 g 0 0 215 160 re f .10 .39 .68 rg BT /F 72 Tf 1 0 0 1 34 43 Tm <00640065> Tj ET'));
    objects.map.set(page.objectNumber,d({Type:n('Page'),Parent:pages,MediaBox:[0,0,215,160],Contents:content,
        Resources:d({Font:d({F:faceRef})})}));
    objects.map.set(pages.objectNumber,d({Type:n('Pages'),Kids:[page],Count:1}));
    objects.map.set(catalog.objectNumber,d({Type:n('Catalog'),Pages:pages}));
    return objects.write(catalog,objects.add(d({Title:'Synthetic CID-keyed CFF calibration marks'})),'1.7');
}

const generators=[fontAtlas,type1,stencil,colors,compressedObjects,cidType0];
const witnesses = files.map((file,index)=>({file,index,external:true})).concat([
    {file:'pdf17-inline-cmap-and-font-filters.pdf',index:0,external:false},
    {file:'pdf17-inline-type1-font-filters.pdf',index:1,external:false},
    {file:'pdf20-inline-stencil-and-thumbnail-filters.pdf',index:2,external:false},
    {file:'pdf17-inline-cid-keyed-cff-font-filters.pdf',index:5,external:false},
]);
const make=(index,external)=>generators[index](external);

function generate() {
    mkdirSync(fixtures,{recursive:true});
    const manifest=witnesses.map(({file,index,external})=>{
        const bytes=make(index,external);
        writeFileSync(join(fixtures,file),bytes);
        return {file,sha256:sha(bytes),inlineSha256:sha(make(index,false))};
    });
    // Generate the equivalent ordinary inline file directly from the source data for the independent renderer.
    writeFileSync(join(fixtures,'manifest.json'),JSON.stringify(manifest,null,2)+'\n');
}
function pixel(canvas,x,y) {
    return [...canvas.getContext('2d').getImageData(x,canvas.height-y,1,1).data];
}
function filled(canvas,x,y,channel) {
    const rgb=pixel(canvas,x,y);
    assert.ok(rgb[channel] > 120 && rgb[channel] > rgb[(channel+1)%3]+32,[x,y,rgb].join(' '));
}
async function echo(path, bytes, layers) {
    const document=createPdfPreviewDocumentSource(path,bytes,{environmentBonds,layers});
    const snapshot=await document.createPreviewSnapshot(id=>id,{pageOffset:0,pageLimit:1});
    const page=snapshot.pages[0];
    const imageCache=new Map();
    for (const source of page.images) {
        const image=await document.readImageResourceBuffer(source.resourceId);
        imageCache.set(source.resourceId,await loadImage(image.buffer));
    }
    const canvas=createCanvas(1,1);
    await renderPdfPageToCanvas({canvas,page,renderResources:snapshot.renderResources,scale:1,browserRuntime,sharedImageCache:imageCache});
    return { canvas, png:canvas.toBuffer('image/png'), page, snapshot };
}
async function poppler(file) {
    const png=execFileSync('pdftoppm',['-r','72','-f','1','-l','1','-png','-singlefile',file],{stdio:['ignore','pipe','pipe']});
    const image=await loadImage(png);
    const canvas=createCanvas(image.width,image.height);
    canvas.getContext('2d').drawImage(image,0,0);
    return {canvas,png};
}
function checkGraphics(index,rendered) {
    const {canvas}=rendered;
    if (index===0) {
        for (const [x,y] of [[39,261],[60,258],[112,258],[273,245],[275,137],[441,242],[440,135],[470,127]]) {
            assert.ok(pixel(canvas,x,y)[0]<65, 'embedded glyph pixel '+x+','+y);
        }
    } else if (index===1) {
        const rgba=canvas.getContext('2d').getImageData(0,0,canvas.width,canvas.height).data;
        let painted=0;
        for(let i=0;i<rgba.length;i+=4) if(rgba[i+3]>0 && Math.min(rgba[i],rgba[i+1],rgba[i+2])<100) painted++;
        assert.ok(painted>2000,'actual ink from the Type 1 outlines');
    } else if (index===2) {
        filled(canvas,35,108,2);
        filled(canvas,213,108,0);
        assert.deepEqual(pixel(canvas,64,108),[255,255,255,255]);
        assert.deepEqual(pixel(canvas,294,108),[255,255,255,255]);
    } else if (index===5) {
        filled(canvas,41,68,2);
        filled(canvas,116,68,2);
    } else if (index===4) {
        const full=pixel(canvas,55,62);
        const faded=pixel(canvas,195,62);
        assert.ok(full[2]>full[0]+80 && faded[0]>full[0]+120 && faded[2]>faded[0]+22,
            [full,faded].join(' / '));
    } else {
        const value=pixel(canvas,195,65);
        assert.ok(value[1]>value[0]+55 && value[2]>value[0]+45,value.join(','));
    }
}
function assertStoredBytes(before,after) {
    for (const [key,entry] of before.objects) {
        if (entry.value.kind==='stream' || entry.value?.entries?.Type?.value==='Filespec') {
            assert.deepEqual(after.objects.get(key)?.value,entry.value,'preserve native AST object '+key);
        }
    }
}
async function verify() {
    mkdirSync(proof,{recursive:true});
    const originalListing=JSON.parse(readFileSync(join(fixtures,'manifest.json'),'utf8'));
    const results=[];
    const misdirected=s('q Q',{F:'not-an-attached-file.bin'});
    assert.throws(()=>decodePdfEmbeddedStreamData(new Map(),misdirected),/no embedded data/);
    for (const [position,{index,file,external}] of witnesses.entries()) {
        const source=join(fixtures,file), input=readFileSync(source), before=parsePdfDocumentModel(input);
        assert.equal(sha(input),originalListing[position].sha256);
        const inline=make(index,false);
        assert.equal(sha(inline),originalListing[position].inlineSha256);
        const oracle=join(proof,'inline-'+file);
        writeFileSync(oracle,inline);
        const verified=await echo(source,input);
        const independent=await poppler(oracle);
        checkGraphics(index,verified);
        checkGraphics(index,independent);
        const inlineEcho=await echo(oracle,inline);
        assert.equal(sha(verified.png),sha(inlineEcho.png),'embedded source must paint the same pixel image as the inline seed');
        if (index===0) {
            const map=parsePdfToUnicodeCMap(before.resolve(ref(14)),before.objects);
            assert.deepEqual(['41','8101','8102','70','71','72'].map(code=>map.get(code)),['Ω','字','🚀','a','b','c']);
            assert.ok(verified.page.textItems.some(item=>item.text.includes('Ω字🚀')));
        }
        const session=createPdf2DocumentSession(source,input,{environmentBonds});
        let bytes;
        try {
            assert.equal(session.apply({kind:'pdf.setMetadata',values:{Subject:'PDF stream storage verified'}}).changed,true);
            assert.equal(session.undo(),true);
            assert.equal(session.redo(),true);
            bytes=Buffer.from(session.save());
        } finally {session.close();}
        const reopened=join(proof,'reopened-'+file);
        writeFileSync(reopened,bytes);
        const after=parsePdfDocumentModel(bytes);
        assertStoredBytes(before,after);
        assert.equal(after.header.version,before.header.version);
        assert.equal(after.resolve(after.trailer.entries.Info).entries.Subject,'PDF stream storage verified');
        const reopenedPixels=await echo(reopened,bytes);
        assert.equal(sha(reopenedPixels.png),sha(verified.png));
        if (index===2) {
            const thumbs=extractPdfCatalogResources(after).thumbnails;
            assert.deepEqual(thumbs.map(({width,height})=>[width,height]),[[8,4]]);
            const originalThumbnail=readPdfAuthoredThumbnail(before,1,environmentBonds);
            const thumbnail=readPdfAuthoredThumbnail(after,1,environmentBonds);
            assert.deepEqual(thumbnail,originalThumbnail);
            const nativeFormat=runtimeFormat({context:async()=>({createCanvas,DOMMatrix,Image})},{existsSync,readFileSync},{spawn});
            const id='scoped-thumbnail-check';
            await nativeFormat.open({id,name:reopened,bytes,history:[],cursor:0,cleanCursor:0});
            let result;
            try {
                result=await nativeFormat.project(id,{view:'page-thumbnail',page:1});
                await assert.rejects(nativeFormat.project(id,{view:'page-thumbnail',page:2}),/嵌入缩略图/u);
            } finally {nativeFormat.close(id);}
            assert.deepEqual(Buffer.from(result.image,'base64'),thumbnail.bytes);
            const image=await loadImage(thumbnail.bytes);
            const canvas=createCanvas(image.width,image.height);
            canvas.getContext('2d').drawImage(image,0,0);
            assert.deepEqual(pixel(canvas,1,3),[31,91,177,255]);
            assert.deepEqual(pixel(canvas,6,3),[213,71,40,255]);
            const hidden=await echo(reopened,bytes,{usage:'View',visibility:{'ocg:4:0':false}});
            assert.deepEqual(pixel(hidden.canvas,35,108),[255,255,255,255]);
            assert.deepEqual(pixel(hidden.canvas,213,108),[255,255,255,255]);
        }
        if (index===5) assert.ok(verified.page.textItems.some(item=>item.text==='XY'));
        if (index===4) {
            assert.equal(after.objectSources.get('4 0').objectStreamNumber,7);
            assert.equal(after.objectSources.get('10 0').objectStreamNumber,8);
            assert.equal(after.inspectObjectSyntax('10:0').space,'decoded-object-stream');
            assert.deepEqual(after.resolve(ref(8)).dict.entries.Extends,ref(7));
            assert.throws(()=>decodePdfEmbeddedStreamData(after.objects,after.resolve(ref(8)),{limits:{maxDecodedBytes:8}}),/resource budget/u);
        }
        if (index===3 && external) {
            const editing=createPdf2DocumentSession(reopened,bytes,{environmentBonds});
            const selected=reopenedPixels.page.textItems.find(item=>item.text==='Calibration baseline');
            assert.ok(selected?.editTarget,JSON.stringify(selected));
            assert.equal(editing.apply({kind:'pdf.replaceText',pageNumber:1,target:selected.editTarget,text:'Calibration updated'}).changed,true);
            const revised=Buffer.from(editing.save());
            editing.close();
            const revisedPath=join(proof,'content-edited-'+file);
            writeFileSync(revisedPath,revised);
            const finalModel=parsePdfDocumentModel(revised);
            const contents=finalModel.getPages()[0].dict.entries.Contents;
            const label=finalModel.resolve(contents.at(-1));
            assert.ok(!('F' in label.dict.entries) && label.data.includes(Buffer.from('Calibration updated')));
            assert.ok((await echo(revisedPath,revised)).page.textItems.some(item=>item.text==='Calibration updated'));
        }
        writeFileSync(join(proof,'echo-'+basename(file)+'.png'),reopenedPixels.png);
        writeFileSync(join(proof,'reference-'+basename(file)+'.png'),independent.png);
        results.push({source,reopened,sourceSha256:sha(input),reopenedSha256:sha(bytes),pages:1,
            version:after.header.version, status:'verified',echo:sha(reopenedPixels.png),
            independentRenderer:{name:'Poppler',sha256:sha(independent.png),representation:external ? 'independently authored inline equivalent' : 'source representation'}});
    }
    const lock=join(tree,'tree-lock.sha256');
    const exactRuntime=realpathSync(engine)===realpathSync(join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime'));
    const treeLock=exactRuntime && existsSync(lock) ? readFileSync(lock,'utf8').trim() : undefined;
    writeFileSync(join(proof,'roundtrip.json'),JSON.stringify({summary:{files:results.length,verified:results.length,unverified:0,treeLock},results},null,2)+'\n');
    console.log(JSON.stringify({verified:results.length,independentRenderer:'Poppler on inline equivalents'}));
}
if (action==='generate') generate();
else if (action==='verify') await verify();
else throw new Error('Use generate or verify with a fixture directory.');
