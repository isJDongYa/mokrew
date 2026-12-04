import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {spawn,execFileSync} from 'node:child_process';
import {existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {createCanvas,DOMMatrix,Image,loadImage} from '@napi-rs/canvas';

const [action,fixturesArgument,outputArgument]=process.argv.slice(2);
const fixtures=resolve(fixturesArgument);
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const formatRoot=join(tree,'node_modules/@mokrew/growth.document.pdf/dist');
const load=path=>import(pathToFileURL(join(formatRoot,path)).href);
const native=path=>load('engine/pdfRuntime/'+path);
const {createPdfFile}=await native('document/pdfIncrementalUpdate.js');
const {createPdf2DocumentSession}=await native('editing/pdfDocumentSession.js');
const {parsePdfDocumentModel}=await native('document/pdfDocumentModel.js');
const n=value=>({kind:'name',value});
const d=entries=>({kind:'dict',entries});
const stream=(data,entries={})=>({kind:'stream',data:Buffer.from(data),dict:d(entries)});
const hash=value=>createHash('sha256').update(value).digest('hex');
const pdfName='pdf17-nested-survey-navigation.pdf';
const labels=['Survey volume / page pointer','Survey volume / named pointer','Return from survey volume'];
const blue=[18,75,146], green=[26,111,82], ochre=[159,91,34];
const canvasEnvironment={context:async()=>({createCanvas,DOMMatrix,Image})};

function author(title,pages,catalogOptions) {
    const objects=[];
    function add(value) {
        const ref={kind:'ref',objectNumber:objects.length+1,generationNumber:0};
        objects.push({ref,value}); return ref;
    }
    function set(ref,value) {objects[ref.objectNumber-1].value=value;}
    const root=add(null), pageTree=add(null);
    const pageRefs=pages.map(()=>add(null));
    const font=add(d({Type:n('Font'),Subtype:n('Type1'),BaseFont:n('Helvetica'),Encoding:n('WinAnsiEncoding')}));
    const resources=d({Font:d({F:font})});
    const area=[0,0,360,230];
    const placeText=(words,x,y,size)=>'BT /F '+size+' Tf '+x+' '+y+' Td ('+words+') Tj ET';
    const api={
        add, pageRefs,
        line(color,x,y,w,h) {return color.map(v=>v/255).join(' ')+' rg '+[x,y,w,h].join(' ')+' re f';},
        file(name,bytes) {
            const data=add(stream(bytes,{Type:n('EmbeddedFile'),Subtype:n('application/pdf'),Params:d({Size:bytes.length})}));
            return add(d({Type:n('Filespec'),F:name,UF:name,EF:d({F:data,UF:data})}));
        },
        annotation(subtype,page,rect,fields) {
            const [x,y,r,t]=rect;
            const appearance=add(stream('0.18 .37 .61 RG 1 w 1 1 '+[r-x-2,t-y-2].join(' ')+' re S',
                {Type:n('XObject'),Subtype:n('Form'),BBox:[0,0,r-x,t-y],Resources:d({})}));
            return add(d({Type:n('Annot'),Subtype:n(subtype),P:page,Rect:rect,F:4,AP:d({N:appearance}),...fields}));
        },
    };
    const catalog=catalogOptions?.(api) ?? {};
    for (const [idx,info] of pages.entries()) {
        const {color,heading,caption,controls=[]}=info;
        const body=['1 g 0 0 360 230 re f',api.line(color,0,165,360,65),'1 g',
            placeText(heading,22,194,20),'0.07 .13 .19 rg',placeText(caption,22,143,11),
            ...controls.map((label,index)=>placeText(label,32,111-index*29,12))].join('\n');
        set(pageRefs[idx],d({Type:n('Page'),Parent:pageTree,MediaBox:area,Resources:resources,Contents:add(stream(body)),
            ...(catalog.annotations?.[idx] ? {Annots:catalog.annotations[idx]} : {})}));
    }
    set(pageTree,d({Type:n('Pages'),Count:pageRefs.length,Kids:pageRefs}));
    const {annotations:_annotations,...entries}=catalog;
    set(root,d({Type:n('Catalog'),Pages:pageTree,...entries}));
    return createPdfFile(objects,root,add(d({Title:title})),'1.7');
}

function generate() {
    const leaf=author('Calibration sheet',[
        {heading:'Calibration sheet',caption:'Reference equipment and inspection history',color:green},
        {heading:'Calibrated gate results',caption:'Survey verification and two benchmark points',color:blue},
    ],({pageRefs,add})=>({Names:d({Dests:add(d({Names:['benchmarks',[pageRefs[1],n('Fit')]]}))})}));
    const volume=author('Survey volume',[{heading:'Survey volume',caption:'Calibration sheet is attached here.',color:green}],({pageRefs,add,file,annotation})=>({
        Names:d({Dests:add(d({Names:['evidence',[pageRefs[0],n('Fit')]]}))}),
        annotations:{0:[annotation('FileAttachment',pageRefs[0],[25,85,49,109],
            {NM:'calibration-sheet',Contents:'Calibration sheet',FS:file('calibration.pdf',leaf),Name:n('Paperclip')})]},
    }));
    const root=author('North pier review dossier',[
        {heading:'North pier review dossier',caption:'Follow the embedded reference links in this dossier.',color:ochre,controls:labels},
        {heading:'Harbor operations',caption:'Sign-off remains in the current document.',color:green},
    ],({pageRefs,add,file,annotation})=>{
        const stored=file('survey-volume.pdf',volume);
        const selectors=[
            {child:{R:n('C'),P:0,A:0},destination:[1,n('Fit')]},
            {child:{R:n('C'),P:'evidence',A:'calibration-sheet'},destination:'benchmarks'},
            {child:{R:n('P')},destination:[1,n('Fit')]},
        ];
        return {Names:d({EmbeddedFiles:add(d({Names:['survey-volume.pdf',stored]}))}),
            annotations:{0:selectors.map(({child,destination},index)=>annotation('Link',pageRefs[0],[25,103-index*29,286,124-index*29],{
                NM:'route-'+index, Contents:labels[index], A:d({Type:n('Action'),S:n('GoToE'),NewWindow:false,D:destination,
                    T:d({R:n('C'),N:'survey-volume.pdf',T:add(d(child))})}),
            }))}};
    });
    mkdirSync(fixtures,{recursive:true});
    writeFileSync(join(fixtures,pdfName),root);
    writeFileSync(join(fixtures,'calibration-source.bin'),leaf);
    writeFileSync(join(fixtures,'manifest.json'),JSON.stringify({name:pdfName,sha256:hash(root),calibrationSha256:hash(leaf),labels},null,2)+'\n');
}

async function getPixel(bytes,x,y) {
    const image=await loadImage(bytes);
    const canvas=createCanvas(image.width,image.height);
    const ctx=canvas.getContext('2d');
    ctx.drawImage(image,0,0);
    return [...ctx.getImageData(Math.round(x*image.width),Math.round(y*image.height),1,1).data].slice(0,3);
}

async function verify() {
    const output=resolve(outputArgument);
    mkdirSync(output,{recursive:true});
    const {create}=await load('format.js');
    const filename=join(fixtures,pdfName);
    const original=readFileSync(filename);
    const manifest=JSON.parse(readFileSync(join(fixtures,'manifest.json'),'utf8'));
    assert.equal(hash(original),manifest.sha256);
    const leaf=readFileSync(join(fixtures,'calibration-source.bin'));
    assert.equal(hash(leaf),manifest.calibrationSha256);
    const extracted=join(output,'calibration-independent.pdf');
    writeFileSync(extracted,leaf);
    const targetReference=execFileSync('pdftoppm',['-r','72','-f','2','-l','2','-png','-singlefile',extracted]);
    assert.deepEqual(await getPixel(targetReference,.92,.09),blue);
    const model=parsePdfDocumentModel(original);
    const refs=model.resolve(model.getPages()[0].dict.entries.Annots);
    const id=ref=>'annot:'+ref.objectNumber+':'+ref.generationNumber;
    async function inspect(bytes,path,phase) {
        const format=create(canvasEnvironment,{existsSync,readFileSync},{spawn});
        await format.open({id:path,name:pdfName,bytes,history:[],cursor:0,cleanCursor:0});
        try {
            const results=[];
            for (const [i,ref] of refs.entries()) {
                const actual=await format.project(path,{view:'embedded-link',page:1,annotationId:id(ref)});
                assert.equal(actual.page,2);
                assert.equal(actual.total,2);
                const image=Buffer.from(actual.image,'base64');
                assert.deepEqual(await getPixel(image,.92,.09),i<2 ? blue : green);
                writeFileSync(join(output,phase+'-target-'+i+'.png'),image);
                results.push({name:actual.name,page:actual.page,sha256:hash(image)});
            }
            assert.deepEqual(results[0],results[1]);
            return results;
        } finally {await format.release();}
    }
    const sourceResults=await inspect(original,filename,'original');
    writeFileSync(join(output,'poppler-target.png'),targetReference);
    const session=createPdf2DocumentSession(filename,original);
    let saved;
    try {
        assert.equal(session.apply({kind:'pdf.moveAnnotation',pageNumber:1,annotationId:id(refs[0]),x:34,y:106}).changed,true);
        assert.equal(session.undo(),true); assert.equal(session.redo(),true);
        saved=Buffer.from(session.save());
    } finally {session.close();}
    const reopened=join(output,'native-navigation-reopened.pdf');
    writeFileSync(reopened,saved);
    assert.deepEqual((await inspect(saved,reopened,'reopened')),sourceResults);
    const next=parsePdfDocumentModel(saved);
    assert.deepEqual(next.resolve(refs[0]).entries.A,model.resolve(refs[0]).entries.A);
    assert.deepEqual(next.resolve(refs[0]).entries.Rect,[34,106,295,127]);
    assert.deepEqual(original,readFileSync(filename));
    writeFileSync(join(output,'verified-navigation.json'),JSON.stringify({sourceSha256:hash(original),savedSha256:hash(saved),routes:sourceResults},null,2)+'\n');
}

if (action==='generate') generate();
else if (action==='verify') await verify();
else throw new Error('Use generate or verify with a fixture directory and optional proof directory.');
