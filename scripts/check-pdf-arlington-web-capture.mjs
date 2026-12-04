import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {createHash} from 'node:crypto';
import {existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {createServer} from 'node:http';
import {createRequire} from 'node:module';
import {once} from 'node:events';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {deflateSync} from 'node:zlib';
import {createCanvas,DOMMatrix,Image,loadImage} from '@napi-rs/canvas';

const [operation,fixtureDir,reportDir]=process.argv.slice(2);
const folder=resolve(fixtureDir);
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const native=join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const load=(root,path)=>import(pathToFileURL(join(root,path)).href);
const {createPdfFile,createPdfIncrementalUpdate}=await load(native,'document/pdfIncrementalUpdate.js');
const {createPdf2DocumentSession}=await load(native,'editing/pdfDocumentSession.js');
const {parsePdfDocumentModel}=await load(native,'document/pdfDocumentModel.js');
const {createPdfPreviewDocumentSource,readPdfDocumentBuffer}=await load(native,'pdfEngine.js');
const {renderPdfPageToCanvas}=await load(join(tree,'node_modules/@mokrew/document/dist/canvas'),'pdfCanvasDevice.js');
const {decodePdfEmbeddedStreamData}=await load(native,'filters/pdfEmbeddedStreamData.js');
const digest=(bytes,algorithm='sha256')=>createHash(algorithm).update(bytes).digest();
const sha=value=>digest(value).toString('hex');
const n=value=>({kind:'name',value});
const d=entries=>({kind:'dict',entries});
const stream=(data,entries={})=>({kind:'stream',data:Buffer.from(data),dict:d(entries)});
const byteString=data=>({kind:'hex-bytes',data});
const post=process.argv.includes('--post');
const filename=post?'pdf17-north-loop-post-archive.pdf':'pdf17-north-loop-web-archive.pdf';
const timestamp='D:20261203091000Z';
const title='North Loop inspection portal';
const summary='Review gate 12 clearance before night dispatch.';
const postType='application/json';
const postBody=JSON.stringify({gate:12,view:'inspection',language:'en-GB'});

function pdfFromCapture(capture) {
    const refs=[];
    function add(value) {
        const ref={kind:'ref',objectNumber:refs.length+1,generationNumber:0};
        refs.push({ref,value}); return ref;
    }
    function set(ref,value) {refs[ref.objectNumber-1].value=value}
    const root=add(null), pages=add(null), page=add(null);
    const font=add(d({Type:n('Font'),Subtype:n('Type1'),BaseFont:n('Helvetica'),Encoding:n('WinAnsiEncoding')}));
    const imageId=digest(capture.image,'md5');
    const pageId=digest(Buffer.concat([capture.html,imageId]),'md5');
    const textId=digest(Buffer.from(title+'\n'+summary),'md5');
    const image=add(stream(deflateSync(capture.rgb),{Type:n('XObject'),Subtype:n('Image'),Width:64,Height:40,ColorSpace:n('DeviceRGB'),
        BitsPerComponent:8,Filter:n('FlateDecode'),ID:byteString(imageId)}));
    const content=add(stream('1 g 0 0 460 320 re f .09 .20 .34 rg 0 238 460 82 re f 1 g BT /F 22 Tf 30 265 Td ('+title+
        ') Tj ET .09 .20 .34 rg BT /F 13 Tf 30 204 Td ('+summary+') Tj ET q 256 0 0 160 30 25 cm /Diagram Do Q'));
    set(pages,d({Type:n('Pages'),Count:1,Kids:[page]}));
    set(page,d({Type:n('Page'),Parent:pages,MediaBox:[0,0,460,320],ID:byteString(pageId),
        Resources:d({Font:d({F:font}),XObject:d({Diagram:image})}),Contents:content}));
    const payload=post ? {P:add(stream(deflateSync(Buffer.from(postBody)),{Filter:n('FlateDecode')})),CT:postType} : {};
    const command=add(d({URL:capture.aliases[0],L:1,F:post?5:1,H:'Accept: text/html\r\n',...payload,
        S:d({G:d({PageWidth:460,PageHeight:320}),C:d({'Mokrew:PrintCapture:1.0:text/html':d({UseImages:true})})})}));
    const pageSet=add(d({Type:n('SpiderContentSet'),S:n('SPS'),ID:byteString(pageId),O:[page],
        SI:d({AU:d({U:capture.url,C:[capture.aliases]}),TS:timestamp,E:'D:20270103091000Z',S:0,C:command}),
        CT:'text/html; charset=UTF-8',TS:timestamp,T:title,TID:byteString(textId)}));
    const imageSet=add(d({Type:n('SpiderContentSet'),S:n('SIS'),ID:byteString(imageId),O:[image],R:72,
        SI:d({AU:capture.imageUrl,TS:timestamp}),CT:'image/png',TS:timestamp}));
    function nameEntries(entries) {
        return entries.sort(([left],[right])=>Buffer.compare(left,right)).flatMap(([key,value])=>[byteString(key),value]);
    }
    const urlTree=add(d({Names:nameEntries([
        ...[...capture.aliases,capture.url].map(url=>[Buffer.from(url),pageSet]),[Buffer.from(capture.imageUrl),imageSet],
    ])}));
    const ids=add(d({Names:nameEntries([[pageId,pageSet],[imageId,imageSet]])}));
    set(root,d({Type:n('Catalog'),Pages:pages,Lang:'en-GB',SpiderInfo:d({V:1,C:[command]}),Names:d({URLS:urlTree,IDS:ids})}));
    return createPdfFile(refs,root,add(d({Title:title,CreationDate:timestamp})),'1.7');
}

async function generate() {
    const canvas=createCanvas(64,40), context=canvas.getContext('2d');
    context.fillStyle='#124a86'; context.fillRect(0,0,64,40);
    context.fillStyle='#f0a52b'; context.fillRect(22,8,26,24);
    const chart=canvas.toBuffer('image/png');
    const page=Buffer.from('<!doctype html><html lang="en"><meta charset="utf-8"><title>'+title+'</title><body><h1>'+title+
        '</h1><p>'+summary+'</p><img src="/diagram.png" alt="Gate 12"></body></html>');
    const redirects=new Map([['/start','/latest'],['/latest','/north-loop.html']]);
    const server=createServer(async (request,response)=>{
        if (post && request.url!=='/diagram.png') {
            const chunks=[];
            for await (const chunk of request) chunks.push(chunk);
            if (request.method!=='POST' || request.headers['content-type']!==postType || Buffer.concat(chunks).toString()!==postBody) {
                response.writeHead(400).end();
                return;
            }
        }
        if (redirects.has(request.url)) {
            response.writeHead(post?307:302,{Location:redirects.get(request.url)}).end();
        } else if (request.url==='/north-loop.html') {
            response.writeHead(200,{'Content-Type':'text/html; charset=UTF-8'}).end(page);
        } else if (request.url==='/diagram.png') {
            response.writeHead(200,{'Content-Type':'image/png'}).end(chart);
        } else response.writeHead(404).end();
    });
    server.listen(0,'127.0.0.1');
    await once(server,'listening');
    try {
        const origin='http://127.0.0.1:'+server.address().port;
        const aliases=[];
        let current=origin+'/start';
        for (;;) {
            const response=await fetch(current,{redirect:'manual',
                headers:{Accept:'text/html',...(post?{'Content-Type':postType}:{})},
                ...(post?{method:'POST',body:postBody}:{})});
            if (response.status===200) {
                const html=Buffer.from(await response.arrayBuffer());
                assert.deepEqual(html,page);
                const imageUrl=new URL('/diagram.png',current).href;
                const image=Buffer.from(await (await fetch(imageUrl)).arrayBuffer());
                assert.deepEqual(image,chart);
                const decoded=await loadImage(image);
                const raster=createCanvas(64,40);
                raster.getContext('2d').drawImage(decoded,0,0);
                const rgba=raster.getContext('2d').getImageData(0,0,64,40).data;
                const rgb=Buffer.alloc(64*40*3);
                for (let offset=0,pixel=0;offset<rgba.length;offset+=4,pixel+=3) {
                    rgb[pixel]=rgba[offset]; rgb[pixel+1]=rgba[offset+1]; rgb[pixel+2]=rgba[offset+2];
                }
                const bytes=pdfFromCapture({aliases,url:current,imageUrl,html,image,rgb});
                mkdirSync(folder,{recursive:true});
                writeFileSync(join(folder,filename),bytes);
                writeFileSync(join(folder,'north-loop.html'),html);
                writeFileSync(join(folder,'diagram.png'),image);
                writeFileSync(join(folder,'manifest.json'),JSON.stringify({filename,sha256:sha(bytes),aliases,url:current,imageUrl,
                    htmlSha256:sha(html),imageSha256:sha(image),...(post?{postedBodySha256:sha(postBody)}:{})},null,2)+'\n');
                return;
            }
            assert.equal(response.status,post?307:302);
            aliases.push(current);
            assert.ok(aliases.length<5);
            current=new URL(response.headers.get('location'),current).href;
        }
    } finally { await new Promise((accept,reject)=>server.close(error=>error ? reject(error) : accept())); }
}

const options={environmentBonds:{requireById:id=>({
    'mokrew.trait.environment.filesystem':{existsSync,readFileSync},
    'mokrew.trait.environment.module':{createRequire},
}[id])}};
async function referencePixels(path,bytes) {
    const preview=createPdfPreviewDocumentSource(path,bytes,options);
    const snapshot=await preview.createPreviewSnapshot(id=>id,{pageOffset:0,pageLimit:1});
    const canvas=createCanvas(1,1);
    const imageCache=new Map();
    for (const asset of snapshot.pages[0].images) {
        const {buffer}=await preview.readImageResourceBuffer(asset.resourceId);
        imageCache.set(asset.resourceId,await loadImage(buffer));
    }
    await renderPdfPageToCanvas({canvas,page:snapshot.pages[0],renderResources:snapshot.renderResources,scale:1,
        sharedImageCache:imageCache,browserRuntime:{window:{Image,DOMException,DOMMatrix},document:{createElement:()=>createCanvas(1,1)}}});
    const png=execFileSync('pdftoppm',['-r','72','-f','1','-l','1','-png','-singlefile',path]);
    const other=await loadImage(png);
    const independent=createCanvas(other.width,other.height);
    independent.getContext('2d').drawImage(other,0,0);
    for (const raster of [canvas,independent]) {
        const context=raster.getContext('2d');
        assert.deepEqual([...context.getImageData(46,230,1,1).data],[18,74,134,255]);
        assert.deepEqual([...context.getImageData(140,209,1,1).data],[240,165,43,255]);
    }
    return {echo:canvas.toBuffer('image/png'),poppler:png};
}

async function verify() {
    const out=resolve(reportDir); mkdirSync(out,{recursive:true});
    const originalFile=join(folder,filename);
    const manifest=JSON.parse(readFileSync(join(folder,'manifest.json'),'utf8'));
    const original=readFileSync(originalFile);
    assert.equal(sha(original),manifest.sha256);
    assert.equal(sha(readFileSync(join(folder,'north-loop.html'))),manifest.htmlSha256);
    assert.equal(sha(readFileSync(join(folder,'diagram.png'))),manifest.imageSha256);
    const snapshot=await readPdfDocumentBuffer(originalFile,original,options);
    assert.equal(snapshot.version,'1.7');
    assert.ok(snapshot.pages[0].text.includes(title));
    const capture=snapshot.catalogResources.webCapture;
    assert.equal(capture.version,1);
    assert.deepEqual(capture.commands,[{url:manifest.aliases[0],levels:1,
        ...(post?{method:'POST',contentType:postType,payloadStorage:'stream'}:{})}]);
    const [record]=capture.sets.filter(set=>set.subtype==='SPS');
    assert.deepEqual(record.sources[0].chains,[manifest.aliases]);
    assert.equal(record.sources[0].url,manifest.url);
    assert.equal(capture.sets.find(set=>set.subtype==='SIS').sources[0].url,manifest.imageUrl);
    const pixels=await referencePixels(originalFile,original);
    const session=createPdf2DocumentSession(originalFile,original,options);
    let saved;
    try {
        assert.equal(session.apply({kind:'pdf.setMetadata',values:{Title:'Reviewed North Loop web capture'}}).changed,true);
        saved=Buffer.from(session.save());
    } finally { session.close(); }
    const target=join(out,'native-reopened.pdf');
    writeFileSync(target,saved);
    const fresh=await readPdfDocumentBuffer(target,saved,options);
    assert.deepEqual(fresh.catalogResources.webCapture,capture);
    assert.deepEqual(await referencePixels(target,saved),pixels);
    for (const [engine,bytes] of Object.entries(pixels)) writeFileSync(join(out,engine+'-archive.png'),bytes);
    const model=parsePdfDocumentModel(saved);
    const catalog=model.catalog.entries;
    if (post) {
        const info=model.resolve(catalog.SpiderInfo);
        const command=model.resolve(info.entries.C[0]);
        const payload=decodePdfEmbeddedStreamData(model.objects,model.resolve(command.entries.P));
        assert.equal(sha(payload),manifest.postedBodySha256);
        assert.equal(command.entries.CT,postType);
    }
    const pageTree=model.resolve(model.resolve(catalog.Names).entries.URLS).entries.Names;
    const source=pageTree.filter((_,index)=>index%2===1).find(ref=>model.resolve(ref)?.entries.S.value==='SPS');
    const set=model.resolve(source);
    const revised=createPdfIncrementalUpdate(model,{objects:[{ref:source,value:d({...set.entries,T:'North Loop capture proof'})}]});
    const revisedFile=join(out,'native-capture-title.pdf');
    writeFileSync(revisedFile,revised);
    const renamed=await readPdfDocumentBuffer(revisedFile,revised,options);
    assert.equal(renamed.catalogResources.webCapture.sets.find(item=>item.subtype==='SPS').title,'North Loop capture proof');
    assert.deepEqual(await referencePixels(revisedFile,revised),pixels);
    assert.deepEqual(readFileSync(originalFile),original);
    writeFileSync(join(out,'result.json'),JSON.stringify({sourceSha256:sha(original),reopenedSha256:sha(saved),
        nativeSourceTitleSha256:sha(revised),version:'1.7',sets:capture.sets.length},null,2)+'\n');
    const treeLock=readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim();
    writeFileSync(join(out,'roundtrip.json'),JSON.stringify({summary:{treeLock,files:1,verified:1,unverified:0},
        results:[{source:originalFile,sourceSha256:sha(original),reopened:target,reopenedSha256:sha(saved),version:'1.7',pages:1,
            status:'verified',edit:'pdf.setMetadata',render:Object.fromEntries(Object.entries(pixels).map(([engine,bytes])=>[engine,sha(bytes)]))}]},
        null,2)+'\n');
}

if (operation==='generate') await generate();
else if (operation==='verify') await verify();
else throw new Error('Run with generate or verify, a fixture directory and optionally a proof directory.');
