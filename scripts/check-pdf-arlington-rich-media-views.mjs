import assert from 'node:assert/strict';
import {execFileSync,spawn} from 'node:child_process';
import {createHash} from 'node:crypto';
import {existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {deflateSync} from 'node:zlib';
import {createCanvas,DOMMatrix,Image,loadImage} from '@napi-rs/canvas';

const [mode,fixtureDirectory,reportDirectory]=process.argv.slice(2);
const fixtures=resolve(fixtureDirectory??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf/arlington-rich-media-views');
const output=resolve(reportDirectory??'dist/test-results/pdf-arlington-rich-media-views');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const formatRoot=resolve(process.env.MOKREW_PDF_NATIVE_PACKAGE??join(tree,'node_modules/@mokrew/growth.document.pdf'),'dist');
const runtime=join(formatRoot,'engine/pdfRuntime');
const load=(directory,file)=>import(pathToFileURL(join(directory,file)).href);
const dict=entries=>({kind:'dict',entries});
const name=value=>({kind:'name',value});
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const filename='pdf17-adobe3-reservoir-console.pdf';
const markerList=[
    {name:'Intake alignment',kind:'Navigation',timeMs:500},
    {name:'Outlet reading stable',kind:'Event',timeMs:1500},
];
const colours=[[26,91,120],[141,60,45]];
const shell=(program,args,input)=>execFileSync(program,args,{input,maxBuffer:16*1024*1024,timeout:25000,stdio:['pipe','pipe','pipe']});

function swfAsset() {
    const word=value=>{const result=Buffer.alloc(2);result.writeUInt16LE(value);return result;};
    const tag=(code,value=Buffer.alloc(0))=>Buffer.concat([word(code*64+value.length),value]);
    const bits=[13,...[0,2560,0,1440]].map((value,index)=>value.toString(2).padStart(index===0?5:13,'0')).join('');
    const rect=Buffer.from(bits.padEnd(8*Math.ceil(bits.length/8),'0').match(/.{8}/gu).map(value=>parseInt(value,2)));
    const timeline=Array.from({length:16},(_,index)=>{
        const cue=index===4?markerList[0]:index===12?markerList[1]:undefined;
        return Buffer.concat([
            ...(index===0 || index===8?[tag(9,Buffer.from(colours[index/8]))]:[]),
            ...(cue?[tag(43,Buffer.from(cue.name+'\0'))]:[]),tag(1),
        ]);
    });
    const body=Buffer.concat([rect,word(8*256),word(16),tag(69,Buffer.alloc(4)),...timeline,tag(0)]);
    const header=Buffer.from([70,87,83,8,0,0,0,0]);
    header.writeUInt32LE(header.length+body.length,4);
    return Buffer.concat([header,body]);
}

function flvMetadata(cue) {
    const key=text=>{
        const body=Buffer.from(text,'utf8');
        const length=Buffer.alloc(2);
        length.writeUInt16BE(body.length,0);
        return Buffer.concat([length,body]);
    };
    const amfString=text=>Buffer.concat([Buffer.from([2]),key(text)]);
    const number=Buffer.alloc(9);
    number.writeDoubleBE(cue.timeMs/1000,1);
    const payload=Buffer.concat([amfString('onCuePoint'),Buffer.from([3]),key('name'),amfString(cue.name),key('time'),number,
        key('type'),amfString(cue.kind.toLowerCase()),Buffer.from([0,0,9])]);
    const header=Buffer.alloc(11);
    header[0]=18;
    header.writeUIntBE(payload.length,1,3);
    header.writeUIntBE(cue.timeMs%0x1000000,4,3);
    const trailer=Buffer.alloc(4);
    trailer.writeUInt32BE(header.length+payload.length);
    return Buffer.concat([header,payload,trailer]);
}

function clipAsset() {
    const clip=shell('ffmpeg',['-v','error','-f','lavfi','-i','color=c=0x1a5b78:s=128x72:r=8:d=1',
        '-f','lavfi','-i','color=c=0x8d3c2d:s=128x72:r=8:d=1', '-filter_complex_threads','1','-filter_complex',
        '[0:v][1:v]concat=n=2:v=1[out]','-map','[out]','-threads','1','-c:v','flv','-f','flv','pipe:1']);
    const first=clip.readUInt32BE(5)+4;
    const chunks=[clip.subarray(0,first)];
    let next=0;
    for (let offset=first;offset+15<=clip.length;) {
        const length=clip.readUIntBE(offset+1,3)+15;
        const time=clip.readUIntBE(offset+4,3)+clip[offset+7]*0x1000000;
        while (next<markerList.length && markerList[next].timeMs<=time) chunks.push(flvMetadata(markerList[next++]));
        chunks.push(clip.subarray(offset,offset+length));
        offset+=length;
    }
    assert.equal(next,markerList.length);
    return Buffer.concat(chunks);
}

async function generate() {
    const {createPdfFile}=await load(runtime,'document/pdfIncrementalUpdate.js');
    const objects=[];
    const add=value=>{
        const ref={kind:'ref',objectNumber:objects.length+1,generationNumber:0};
        objects.push({ref,value});
        return ref;
    };
    const assign=(ref,value)=>{objects[ref.objectNumber-1].value=value;};
    const stream=(data,fields={})=>add({kind:'stream',data:Buffer.from(data),dict:dict(fields)});
    const root=add(null), pages=add(null), page=add(null), appendix=add(null);
    const font=add(dict({Type:name('Font'),Subtype:name('Type1'),BaseFont:name('Helvetica')}));
    const fonts={Font:dict({F1:font})};
    const text=(value,x,y,size)=>`BT /F1 ${size} Tf ${x} ${y} Td (${value}) Tj ET\n`;
    const swf=swfAsset(), clip=clipAsset();
    function file(filename,bytes,mime) {
        const embedded=stream(bytes,{Type:name('EmbeddedFile'),Subtype:name(mime),Params:dict({Size:bytes.length})});
        return add(dict({Type:name('Filespec'),F:filename,UF:filename,EF:dict({F:embedded,UF:embedded})}));
    }
    const showcase=file('reservoir-console.swf',swf,'application/x-shockwave-flash');
    const timeline=file('reservoir-timeline.flv',clip,'video/x-flv');
    const markup=stream(deflateSync(Buffer.from('source=reservoir-timeline.flv&legend=Reservoir+inspection','utf8')),
        {Filter:name('FlateDecode')});
    const settingsData=stream('layout=stage&lastControl=flow');
    const markers=markerList.map(cue=>dict({Type:name('CuePoint'),Subtype:name(cue.kind),Name:cue.name,Time:cue.timeMs,
        A:dict({Type:name('Action'),S:name('GoTo'),D:[appendix,name('Fit')]})}));
    const params=add(dict({Type:name('RichMediaParams'),Binding:name('None'),FlashVars:markup,CuePoints:markers,Settings:settingsData}));
    const instance=add(dict({Type:name('RichMediaInstance'),Subtype:name('Flash'),Asset:showcase,Params:params}));
    const config=add(dict({Type:name('RichMediaConfiguration'),Subtype:name('Video'),Name:'Reservoir checks',Instances:[instance]}));
    function image(index) {
        const w=128,h=72, bytes=Buffer.alloc(w*h*3);
        for (let row=0;row<h;row++) for (let col=0;col<w;col++) {
            const chart=(col>8 && col<119 && row>53 && row<59) || (col>90 && col<96 && row>13 && row<55);
            bytes.set(chart?[232,237,235]:colours[index],(row*w+col)*3);
        }
        return stream(deflateSync(bytes),{Type:name('XObject'),Subtype:name('Image'),Width:w,Height:h,ColorSpace:name('DeviceRGB'),
            BitsPerComponent:8,Filter:name('FlateDecode')});
    }
    const snapshots=[image(0),image(1)];
    const views=markerList.map((cue,index)=>{
        const authored=JSON.stringify({record:cue.name,time:cue.timeMs});
        const state=index===0?authored:stream(deflateSync(Buffer.from(authored)),{Filter:name('FlateDecode')});
        return add(dict({Type:name('3DView'),XN:cue.name,IN:index===0?'intake':'outlet',Snapshot:snapshots[index],
            Params:[dict({Instance:instance,Data:state})]}));
    });
    const appearance=stream('220 0 0 120 0 0 cm /Snapshot Do\n',{
        Type:name('XObject'),Subtype:name('Form'),BBox:[0,0,220,120],Resources:dict({XObject:dict({Snapshot:snapshots[0]})})});
    const assets=add(dict({Names:['reservoir-console.swf',showcase,'reservoir-timeline.flv',timeline]}));
    const content=add(dict({Type:name('RichMediaContent'),Assets:assets,Configurations:[config],Views:views}));
    const activation=add(dict({Type:name('RichMediaActivation'),Condition:name('XA'),Configuration:config,View:views[0]}));
    const settings=add(dict({Type:name('RichMediaSettings'),Activation:activation}));
    const annotation=add(dict({Type:name('Annot'),Subtype:name('RichMedia'),P:page,Rect:[24,58,244,178],F:4,
        NM:'reservoir-console',Contents:'Reservoir inspection playback console',RichMediaContent:content,RichMediaSettings:settings,
        AP:dict({N:appearance})}));
    const body=stream('.96 .98 .99 rg 0 0 430 285 re f .08 .16 .23 rg '+text('Reservoir inspection',24,245,25)+
        text('Saved checks for inlet and outlet flow',24,222,12)+text('Use the media panel to see captured views.',24,28,11));
    assign(page,dict({Type:name('Page'),Parent:pages,MediaBox:[0,0,430,285],Contents:body,Resources:dict(fonts),Annots:[annotation]}));
    const reference=stream('.96 .98 .99 rg 0 0 430 285 re f .08 .16 .23 rg '+text('Reference captures',24,245,25)+
        text('Intake alignment',24,197,13)+text('Outlet reading stable',224,197,13)+
        'q 164 0 0 94 24 85 cm /Intake Do Q q 164 0 0 94 224 85 cm /Outlet Do Q\n');
    assign(appendix,dict({Type:name('Page'),Parent:pages,MediaBox:[0,0,430,285],Contents:reference,
        Resources:dict({...fonts,XObject:dict({Intake:snapshots[0],Outlet:snapshots[1]})})}));
    assign(pages,dict({Type:name('Pages'),Kids:[page,appendix],Count:2}));
    assign(root,dict({Type:name('Catalog'),Pages:pages,Extensions:dict({ADBE:dict({BaseVersion:name('1.7'),ExtensionLevel:3})})}));
    const info=add(dict({Title:'Reservoir inspection console',Creator:'mokrew test1'}));
    const bytes=createPdfFile(objects,root,info,'1.7');
    mkdirSync(fixtures,{recursive:true});
    writeFileSync(join(fixtures,filename),bytes);
    writeFileSync(join(fixtures,'manifest.json'),JSON.stringify({filename,version:'1.7',sha256:sha(bytes),
        assetSha256:{swf:sha(swf),flv:sha(clip)},sources:[
            'https://pdfa.org/resource/pdf-specification-archive/',
            'https://manualzz.com/doc/45623884/adobe-acrobat-sdk-9.0-supplement-manual',
        ],scope:'Authored image captures, FLV video and timed FLV data, SWF timeline and PDF state declarations. No Flash execution or state restoration is asserted.'},null,2)+'\n');
}

async function pixel(bytes,x,y) {
    const image=await loadImage(bytes);
    const context=createCanvas(image.width,image.height).getContext('2d');
    context.drawImage(image,0,0);
    return [...context.getImageData(Math.floor(image.width*x),Math.floor(image.height*y),1,1).data].slice(0,3);
}

function independentFlv(bytes) {
    const codec=JSON.parse(shell('ffprobe',['-v','error','-show_entries','stream=codec_name,width,height','-of','json','pipe:0'],bytes)).streams[0];
    assert.deepEqual(codec,{codec_name:'flv1',width:128,height:72});
    const images=shell('ffmpeg',['-v','error','-i','pipe:0','-pix_fmt','rgb24','-f','rawvideo','pipe:1'],bytes);
    const perFrame=128*72*3;
    assert.equal(images.length,16*perFrame);
    for (const [index,frame] of [3,11].entries()) {
        const middle=frame*perFrame+3*(36*128+64);
        const actual=[...images.subarray(middle,middle+3)];
        assert.ok(actual.every((channel,i)=>Math.abs(channel-colours[index][i])<=5),JSON.stringify(actual));
    }
    const received=[];
    for (let index=bytes.readUInt32BE(5)+4;index+15<=bytes.length;) {
        const length=bytes.readUIntBE(index+1,3);
        const offset=index+11;
        const data=bytes.subarray(offset,offset+length);
        if (bytes[index]===18 && data.toString('utf8',3,13)==='onCuePoint') {
            const marker=markerList[received.length];
            assert.ok(data.includes(Buffer.from(marker.name)) && data.includes(Buffer.from(marker.kind.toLowerCase())));
            const timestamp=bytes.readUIntBE(index+4,3)+bytes[index+7]*0x1000000;
            const property=data.indexOf('time');
            assert.equal(data.readDoubleBE(property+5)*1000,marker.timeMs);
            assert.equal(timestamp,marker.timeMs);
            received.push({name:marker.name,timestamp});
        }
        index=offset+length+4;
    }
    assert.equal(received.length,2);
    return received;
}

async function verify() {
    const {create}=await load(formatRoot,'format.js');
    const {parsePdfDocumentModel}=await load(runtime,'document/pdfDocumentModel.js');
    const {effectivePdfVersion,extractPdfSyntax}=await load(runtime,'document/pdfDocumentHeader.js');
    const {decodePdfEmbeddedStreamData}=await load(runtime,'filters/pdfEmbeddedStreamData.js');
    const source=join(fixtures,filename);
    const original=readFileSync(source);
    const manifest=JSON.parse(readFileSync(join(fixtures,'manifest.json'),'utf8'));
    assert.equal(sha(original),manifest.sha256);
    mkdirSync(output,{recursive:true});
    const qpdf=process.env.MOKREW_QPDF??join(tree,'node_modules/@mokrew/sand.process/qpdf/bin/qpdf');
    const renderers={};
    const driver=create({context:async()=>({createCanvas,DOMMatrix,Image})},{existsSync,readFileSync},{spawn});
    const open=(id,bytes)=>driver.open({id,name:filename,bytes,history:[],cursor:0,cleanCursor:0});
    const signal=new AbortController().signal;
    async function inspect(id,path,bytes,expectedView) {
        shell(qpdf,['--check',path]);
        const model=parsePdfDocumentModel(bytes);
        assert.equal(effectivePdfVersion(model),'1.7');
        assert.ok(extractPdfSyntax(model).extensions.some(row=>row.prefix==='ADBE' && row.baseVersion==='1.7' && row.level===3));
        const preview=await driver.project(id,{page:1});
        const annotation=preview.annotationIndex.find(item=>item.subtype==='RichMedia');
        const details=annotation.specialized;
        const views=details.views;
        const instance=details.configurations[0].instances[0];
        assert.equal(details.controls.view.ref,views[expectedView].ref);
        assert.deepEqual(views.map(view=>view.states[0].instanceRef),[instance.ref,instance.ref]);
        assert.deepEqual(views.map(view=>view.states[0].type),['string','stream']);
        assert.equal(instance.flash.binding,'None');
        assert.deepEqual(instance.flash.variables,[{name:'source',value:'reservoir-timeline.flv'},{name:'legend',value:'Reservoir inspection'}]);
        assert.equal(instance.flash.settings.type,'stream');
        assert.deepEqual(instance.flash.cuePoints,markerList.map(cue=>({...cue,actionType:'GoTo'})));
        const a=details.assets;
        assert.deepEqual(a.map(asset=>[asset.format,!!asset.playback]),[['SWF',false],['FLV',false]]);
        const get=asset=>{
            const [objectNumber,generationNumber]=asset.ref.split(':').map(Number);
            return decodePdfEmbeddedStreamData(model.objects,model.resolve({kind:'ref',objectNumber,generationNumber}));
        };
        const swf=get(a[0]);
        assert.equal(sha(swf),manifest.assetSha256.swf);
        assert.equal(swf.toString('ascii',0,3),'FWS');
        assert.equal(swf.readUInt32LE(4),swf.length);
        assert.equal(sha(get(a[1])),manifest.assetSha256.flv);
        const timed=independentFlv(get(a[1]));
        const captureResults=[];
        for (const [index,view] of views.entries()) {
            const rendered=await driver.project(id,{view:'rich-media-view',page:1,annotationId:annotation.id,viewRef:view.ref},signal);
            const png=Buffer.from(rendered.image,'base64');
            assert.deepEqual([rendered.name,rendered.width,rendered.height],[markerList[index].name,128,72]);
            assert.deepEqual(await pixel(png,.37,.48),colours[index]);
            writeFileSync(join(output,`${id}-view-${index+1}.png`),png);
            captureResults.push(sha(png));
        }
        await assert.rejects(driver.project(id,{view:'rich-media-view',page:1,annotationId:annotation.id,viewRef:'1:0'},signal),/快照/u);
        const echo=Buffer.from((await driver.render(id,1,signal)).bytes);
        const poppler=shell('pdftoppm',['-r','72','-f','1','-singlefile','-png',path]);
        const controls=shell('pdftoppm',['-r','72','-f','2','-singlefile','-png',path]);
        for (const png of [echo,poppler]) {
            assert.deepEqual(await pixel(png,.25,.6),colours[0]);
        }
        assert.deepEqual(await pixel(controls,.25,.52),colours[0]);
        assert.deepEqual(await pixel(controls,.69,.52),colours[1]);
        for (const [label,image] of Object.entries({echo,poppler,controls})) writeFileSync(join(output,`${id}-${label}.png`),image);
        renderers[id]={echo:sha(echo),poppler:sha(poppler),captures:captureResults,timed};
        return {annotation,views};
    }
    try {
        await open('source',original);
        const {annotation,views}=await inspect('source',source,original,0);
        const command=viewRef=>({kind:'pdf.setRichMediaInitialView',pageNumber:1,annotationId:annotation.id,viewRef});
        assert.throws(()=>driver.apply('source',command('1:0')),/owned/u);
        assert.equal(driver.apply('source',command(views[1].ref)).changed,true);
        assert.equal(driver.undo('source'),true);
        assert.equal(driver.redo('source'),true);
        const edited=Buffer.from(await driver.serialize('source',false));
        const reopened=join(output,'reservoir-console-native-reopened.pdf');
        writeFileSync(reopened,edited);
        await open('reopened',edited);
        await inspect('reopened',reopened,edited,1);
        assert.notEqual(sha(edited),sha(original));
        assert.deepEqual(renderers.reopened,renderers.source);
        const lock=join(tree,'tree-lock.sha256');
        const treeLock=existsSync(lock)?readFileSync(lock,'utf8').trim():undefined;
        writeFileSync(join(output,'roundtrip.json'),JSON.stringify({summary:{treeLock,files:1,verified:1,unverified:0},results:[
            {status:'verified',source,sourceSha256:sha(original),reopened,reopenedSha256:sha(edited),version:'1.7',pages:2,
                sourceRender:renderers.source,reopenedRender:renderers.reopened,manifest},
        ]},null,2)+'\n');
        console.log('Adobe Level 3 PDF timed FLV data, saved view snapshots and native view selection verified after reopening.');
    } finally {
        await driver.release();
    }
}

if (mode==='generate') await generate();
else if (mode==='verify') await verify();
else throw new Error('Use generate or verify followed by the fixture and proof directories.');
