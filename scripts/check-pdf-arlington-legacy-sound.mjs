import assert from 'node:assert/strict';
import {execFileSync,spawn} from 'node:child_process';
import {createHash} from 'node:crypto';
import {existsSync,mkdirSync,mkdtempSync,readFileSync,rmSync,writeFileSync} from 'node:fs';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {deflateSync} from 'node:zlib';
import {createCanvas,DOMMatrix,Image,loadImage} from '@napi-rs/canvas';

const [mode, fixtureDirectory, reportDirectory]=process.argv.slice(2);
const fixtures=resolve(fixtureDirectory??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf/arlington-legacy-sound');
const output=resolve(reportDirectory??'dist/test-results/pdf-arlington-legacy-sound');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const formatRoot=resolve(process.env.MOKREW_PDF_NATIVE_PACKAGE??join(tree,'node_modules/@mokrew/growth.document.pdf'),'dist');
const runtime=join(formatRoot,'engine/pdfRuntime');
const load=(directory,file)=>import(pathToFileURL(join(directory,file)).href);
const stream=(bytes,entries={})=>({kind:'stream',dict:dict(entries),data:Buffer.from(bytes)});
const dict=entries=>({kind:'dict',entries});
const name=value=>({kind:'name',value});
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const filename='pdf17-equipment-sound-library.pdf';
const version='1.7';
const cases=[
    {name:'Unsigned click',encoding:'Raw',bits:8,channels:1,rate:11025,codec:'u8'},
    {name:'Signed stereo reading',encoding:'Signed',bits:16,channels:2,rate:22050,codec:'s16be'},
    {name:'Packed acoustic reading',encoding:'Signed',bits:12,channels:1,rate:11025},
    {name:'Telephone reference',encoding:'muLaw',bits:8,channels:1,rate:8000,codec:'mulaw'},
    {name:'European line check',encoding:'ALaw',bits:8,channels:1,rate:8000,codec:'alaw'},
    {name:'Embedded AU source',channels:1,rate:8000,codec:'au'},
    {name:'Embedded AIFF source',channels:2,rate:22050,codec:'aiff'},
];
const shell=(program,args,input)=>execFileSync(program,args,{input,maxBuffer:12*1024*1024,timeout:20000,stdio:['pipe','pipe','pipe']});
const qpdf=process.env.MOKREW_QPDF??join(tree,'node_modules/@mokrew/sand.process/qpdf/bin/qpdf');

function signedWave(rate, channels) {
    const pcm=Buffer.alloc(Math.ceil(rate/8)*channels*2);
    for (let index=0;index<pcm.length/2;index++) {
        const pitch=index%channels===0 ? 413 : 687;
        pcm.writeInt16BE(Math.round(Math.sin(Math.floor(index/channels)*Math.PI*2*pitch/rate)*14200),index*2);
    }
    return pcm;
}

function packedFixture() {
    const values=[-2048,2047,-1,0,1234,-1185,60,-4].map(value=>value & 4095);
    const output=Buffer.alloc(values.length*12/8);
    for (let index=0;index<values.length;index+=2) {
        output.writeUIntBE(values[index]*4096 + values[index+1],index*3/2,3);
    }
    return Buffer.concat(Array(64).fill(output));
}

function authoredSound(row) {
    if (!row.codec) return packedFixture();
    const raw=signedWave(row.rate,row.channels);
    const target={u8:'pcm_u8',s16be:'pcm_s16be',mulaw:'pcm_mulaw',alaw:'pcm_alaw',au:'pcm_mulaw',aiff:'pcm_s16be'}[row.codec];
    const command=['-v','error','-f','s16be','-ar',String(row.rate),'-ac',String(row.channels),
        '-i','pipe:0','-c:a',target,'-f',row.codec];
    if (row.codec!=='aiff') return shell('ffmpeg',[...command,'pipe:1'],raw);
    const directory=mkdtempSync(join(tmpdir(),'mokrew-aiff-'));
    try {
        const output=join(directory,'source.aiff');
        shell('ffmpeg',[...command,output],raw);
        return readFileSync(output);
    } finally {
        rmSync(directory,{recursive:true,force:true});
    }
}

async function generate() {
    const {createPdfFile}=await load(runtime,'document/pdfIncrementalUpdate.js');
    const objects=[];
    const add=value=>{
        const ref={kind:'ref',objectNumber:objects.length+1,generationNumber:0};
        objects.push({ref,value});
        return ref;
    };
    const assign=(ref,value)=>{ objects[ref.objectNumber-1].value=value; };
    const root=add(null), pages=add(null), page=add(null), structure=add(null), structItem=add(null);
    const font=add(dict({Type:name('Font'),Subtype:name('Type1'),BaseFont:name('Helvetica'),Encoding:name('WinAnsiEncoding')}));
    const oc=add(dict({Type:name('OCG'),Name:'Equipment audio assets'}));
    const attachmentData=[];
    const text=(words,x,y,size)=>`BT /Helvetica ${size} Tf ${x} ${y} Td (${words}) Tj ET\n`;
    const posterResources=dict({Font:dict({Helvetica:font})});
    const poster=(rgb,label)=>add(stream(rgb+' rg 0 0 176 36 re f '+
        '1 g 12 12 m 23 18 l 12 24 l h f '+text(label,31,13,10),
        {Type:name('XObject'),Subtype:name('Form'),BBox:[0,0,176,36],Resources:posterResources}));
    const review=add(dict({Type:name('Annot'),Subtype:name('Text'),P:page,Rect:[492,23,506,37],F:4,
        Contents:'Reference record for the captured equipment audio'}));
    const annots=cases.map((row,index)=>{
        const bytes=authoredSound(row);
        attachmentData.push({name:row.name,sha256:hash(bytes)});
        const compressed={Filter:[name('FlateDecode')],DecodeParms:[dict({Predictor:1})],DL:bytes.length};
        let data=deflateSync(bytes);
        let fields={Type:name('Sound'),...compressed};
        if (index>=5) {
            // ISO 32000-1 §13.3 permits a self-describing sound file through F.
            const file=index===5?'telephone.au':'stereo.aiff';
            const payload=add(stream(data,{Type:name('EmbeddedFile'),Subtype:name(index===5?'audio/basic':'audio/aiff'),
                Params:dict({Size:data.length})}));
            fields={Type:name('Sound'),F:dict({Type:name('Filespec'),F:file,UF:file,EF:dict({F:payload,UF:payload})}),
                FFilter:compressed.Filter,FDecodeParms:compressed.DecodeParms,DL:bytes.length};
            data=Buffer.alloc(0);
        } else {
            Object.assign(fields,{R:row.rate,C:row.channels,B:row.bits,E:name(row.encoding)});
        }
        const source=add(stream(data,fields));
        const x=index%2===0?24:218, y=237-Math.floor(index/2)*51;
        const appearance=poster('.10 .34 .48',row.name);
        const emphasis=poster('.18 .40 .29',row.name);
        const annotation=add(dict({Type:name('Annot'),Subtype:name('Sound'),P:page,Rect:[x,y,x+176,y+36],F:4,
            Name:name(index===1?'Mic':'Speaker'),Contents:row.name,Sound:source,T:'Recording review',
            NM:'equipment-sound-'+index,M:'D:20261203120000Z',CreationDate:'D:20261203090000Z',
            AP:dict({N:dict({Ready:appearance,Selected:emphasis})}),AS:name('Ready'),Border:[0,0,1,[2,1]],
            C:[.10,.34,.48],CA:.92,OC:oc,...(index===0 ? {StructParent:0,IRT:review,RT:name('R'),
                Subj:'Equipment audio',RC:'<body xmlns="http://www.w3.org/1999/xhtml"><p>Unsigned click</p></body>'}:{}),
        }));
        return annotation;
    });
    const first=annots[0];
    const popup=add(dict({Type:name('Annot'),Subtype:name('Popup'),P:page,Parent:first,Rect:[226,148,391,218],Open:false}));
    objects[first.objectNumber-1].value.entries.Popup=popup;
    const remote=add(stream('',{Type:name('Sound'),F:dict({Type:name('Filespec'),FS:name('URL'),F:'https://example.invalid/absent.au'})}));
    annots.push(add(dict({Type:name('Annot'),Subtype:name('Sound'),P:page,Rect:[218,84,394,120],F:4,
        Sound:remote,Contents:'External asset stays a reference',AP:dict({N:poster('.40 .26 .16','External asset reference')})})));
    assign(structItem,dict({Type:name('StructElem'),S:name('Annot'),P:structure,Pg:page,
        K:dict({Type:name('OBJR'),Pg:page,Obj:first}),Alt:'Unsigned equipment click'}));
    const parentTree=add(dict({Nums:[0,structItem]}));
    assign(structure,dict({Type:name('StructTreeRoot'),K:structItem,ParentTree:parentTree,ParentTreeNextKey:1}));
    const contents=add(stream('.97 .98 .99 rg 0 0 530 335 re f .10 .18 .25 rg '+
        text('Equipment sound library',24,303,23)+text('Recordings for the portable inspection station',24,280,11)+
        text('Left: embedded PCM and G.711 samples',24,39,10)+text('Right: signed and attached audio files',218,39,10)));
    assign(page,dict({Type:name('Page'),Parent:pages,MediaBox:[0,0,530,335],Resources:posterResources,Contents:contents,
        Annots:[...annots,review,popup]}));
    assign(pages,dict({Type:name('Pages'),Kids:[page],Count:1}));
    assign(root,dict({Type:name('Catalog'),Pages:pages,Lang:'en-US',MarkInfo:dict({Marked:true}),StructTreeRoot:structure,
        OCProperties:dict({OCGs:[oc],D:dict({BaseState:name('ON'),Order:[oc]})})}));
    const info=add(dict({Title:'Equipment sound library',Creator:'mokrew test1',ModDate:'D:20261203120000Z'}));
    const bytes=createPdfFile(objects,root,info,version);
    mkdirSync(fixtures,{recursive:true});
    writeFileSync(join(fixtures,filename),bytes);
    writeFileSync(join(fixtures,'manifest.json'),JSON.stringify({filename,version,sha256:hash(bytes),attachmentData,sources:[
        'https://opensource.adobe.com/dc-acrobat-sdk-docs/pdfstandards/PDF32000_2008.pdf#page=514',
        'https://pdf-issues.pdfa.org/32000-2-2020/clause13.html',
    ]},null,2)+'\n');
}

function independentPcm(row, original) {
    if (!row.codec) {
        const samples=[-2048,2047,-1,0,1234,-1185,60,-4];
        const expected=Buffer.alloc(16);
        samples.forEach((value,index)=>expected.writeInt16LE(value*16,index*2));
        return Buffer.concat(Array(64).fill(expected));
    }
    const input=row.codec==='au' || row.codec==='aiff' ? ['-f',row.codec] :
        ['-f',row.codec,'-ar',String(row.rate),'-ac',String(row.channels)];
    return shell('ffmpeg',['-v','error',...input,'-i','pipe:0','-c:a','pcm_s16le','-f','s16le','pipe:1'],original);
}

async function validatePixels(image,phase,renderer) {
    const raster=await loadImage(image);
    const scale=raster.width/530;
    assert.ok(Math.abs(raster.height/335-scale)<.01);
    const surface=createCanvas(raster.width,raster.height);
    const context=surface.getContext('2d');
    context.drawImage(raster,0,0);
    const position=phase==='source'?[171,260]:[177,266];
    const [r,g,b]=context.getImageData(Math.round(position[0]*scale),Math.round((335-position[1])*scale),1,1).data;
    assert.ok(b>103 && g>67 && r<71,`${phase} ${renderer}: ${r},${g},${b}`);
    const supported=renderer==='echo' ? cases.length : 5;
    for (let index=0;index<supported;index++) {
        const x=index%2===0?24:218, y=237-Math.floor(index/2)*51;
        const [red,green,blue]=context.getImageData(
            Math.round((x+157)*scale),Math.round((335-y-14)*scale),1,1).data;
        assert.ok(blue>103 && green>67 && red<71,`${phase} ${renderer} ${index}: ${red},${green},${blue}`);
    }
}

async function verify() {
    const {parsePdfDocumentModel}=await load(runtime,'document/pdfDocumentModel.js');
    const {effectivePdfVersion}=await load(runtime,'document/pdfDocumentHeader.js');
    const {decodePdfEmbeddedStreamData}=await load(runtime,'filters/pdfEmbeddedStreamData.js');
    const {create}=await load(formatRoot,'format.js');
    const manifest=JSON.parse(readFileSync(join(fixtures,'manifest.json'),'utf8'));
    const source=join(fixtures,filename);
    const input=readFileSync(source);
    assert.equal(hash(input),manifest.sha256);
    mkdirSync(output,{recursive:true});
    const driver=create({context:async()=>({createCanvas,DOMMatrix,Image})},{existsSync,readFileSync},{spawn});
    const open=(id,bytes)=>driver.open({id,name:filename,bytes,history:[],cursor:0,cleanCursor:0});
    const signal=new AbortController().signal;
    const validate=async (id,path,bytes)=>{
        shell(qpdf,['--check',path]);
        const model=parsePdfDocumentModel(bytes);
        assert.equal(effectivePdfVersion(model),version);
        const page=model.getPages()[0];
        const annotationPointers=model.resolve(page.dict.entries.Annots);
        const view=await driver.project(id,{page:1});
        const annotations=view.annotationIndex.filter(item=>item.subtype==='Sound');
        assert.equal(annotations.length,8);
        const audio=[];
        for (const [index,row] of cases.entries()) {
            const sound=model.resolve(model.resolve(annotationPointers[index]).entries.Sound);
            const original=decodePdfEmbeddedStreamData(model.objects,sound);
            assert.equal(hash(original),manifest.attachmentData[index].sha256);
            const resource=await driver.asset(id,annotations[index].specialized.stream.playback.resourceId);
            assert.equal(resource.mimeType,'audio/wav');
            const wave=Buffer.from(resource.bytes);
            const metadata=JSON.parse(shell('ffprobe',['-v','error','-f','wav','-show_entries','stream=sample_rate,channels,codec_name',
                '-of','json','pipe:0'],wave)).streams[0];
            assert.deepEqual(metadata,{codec_name:'pcm_s16le',sample_rate:String(row.rate),channels:row.channels});
            const decoded=shell('ffmpeg',['-v','error','-f','wav','-i','pipe:0','-f','s16le','pipe:1'],wave);
            assert.deepEqual(decoded,independentPcm(row,original));
            audio.push({sourceSha256:hash(original),renderedSha256:hash(decoded),name:row.name,sampleRate:row.rate,channels:row.channels});
            writeFileSync(join(output,`${id}-${index+1}.wav`),wave);
        }
        assert.equal(annotations.at(-1).specialized.stream.embedded,false);
        assert.equal(annotations.at(-1).specialized.stream.playback,undefined);
        const external=model.resolve(annotationPointers[7]).entries.Sound;
        assert.equal(await driver.asset(id,`embedded-media:${external.objectNumber}:${external.generationNumber}`),undefined);
        const echo=Buffer.from((await driver.render(id,1,signal)).bytes);
        const poppler=shell('pdftoppm',['-r','72','-singlefile','-png',path]);
        for (const [renderer,png] of Object.entries({echo,poppler})) {
            await validatePixels(png,id,renderer);
            writeFileSync(join(output,`${id}-${renderer}.png`),png);
        }
        return {sha256:hash(bytes),renderers:{echo:hash(echo),poppler:hash(poppler)},audio,annotations};
    };
    try {
        await open('source',input);
        const before=await validate('source',source,input);
        const target=join(output,'equipment-sound-library-native-reopened.pdf');
        const first=before.annotations[0];
        driver.apply('source',{kind:'pdf.moveAnnotation',pageNumber:1,annotationId:first.id,x:27,y:243});
        assert.equal(driver.undo('source'),true);
        assert.equal(driver.redo('source'),true);
        const bytes=Buffer.from(await driver.serialize('source',false));
        writeFileSync(target,bytes);
        await open('reopened',bytes);
        const after=await validate('reopened',target,bytes);
        assert.notEqual(after.sha256,before.sha256);
        assert.deepEqual(after.audio,before.audio);
        assert.deepEqual(after.annotations[0].rect,[27,243,203,279]);
        assert.notEqual(after.renderers.echo,before.renderers.echo);
        assert.notEqual(after.renderers.poppler,before.renderers.poppler);
        const lock=join(tree,'tree-lock.sha256');
        const treeLock=existsSync(lock)?readFileSync(lock,'utf8').trim():undefined;
        writeFileSync(join(output,'roundtrip.json'),JSON.stringify({summary:{treeLock,files:1,verified:1,unverified:0},results:[
            {status:'verified',source,sourceSha256:before.sha256,reopened:target,reopenedSha256:after.sha256,version,pages:1,
                sourceRender:before.renderers,reopenedRender:after.renderers,audio:after.audio,
                appearanceCoverage:{echo:'all seven embedded sounds',poppler:'five inline waveform annotations',
                    limitation:'Poppler does not render file-backed Sound appearances; FFmpeg verifies both attached waveforms.'}},
        ]},null,2)+'\n');
        console.log('Legacy PDF sampling, seven independent audio decodes and two actual page renderers verified after native save.');
    } finally {
        await driver.release();
    }
}

if (mode==='generate') await generate();
else if (mode==='verify') await verify();
else throw new Error('Use generate or verify followed by fixture and proof directories.');
