import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {createHash} from 'node:crypto';
import {existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {createRequire} from 'node:module';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {createCanvas,DOMMatrix,Image} from '@napi-rs/canvas';
import qrcode from 'qrcode';

const [action,fixturesArgument,outputArgument,variant]=process.argv.slice(2);
const pdf417=variant==='pdf417';
const fixtures=resolve(fixturesArgument??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf/arlington-authored-paper-metadata');
const output=resolve(outputArgument??'dist/test-results/pdf-arlington-paper-metadata');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const runtime=join(tree,'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const load=(base,path)=>import(pathToFileURL(join(base,path)).href);
const {writePdfWithFullCrossReference}=await load(runtime,'document/pdfIncrementalUpdate.js');
const {createPdf2DocumentSession}=await load(runtime,'editing/pdfDocumentSession.js');
const {createPdfPreviewDocumentSource}=await load(runtime,'pdfEngine.js');
const {parsePdfDocumentModel}=await load(runtime,'document/pdfDocumentModel.js');
const {renderPdfPageToCanvas}=await load(join(tree,'node_modules/@mokrew/document/dist/canvas'),'pdfCanvasDevice.js');
const name=value=>({kind:'name',value});
const dict=entries=>({kind:'dict',entries});
const digest=bytes=>createHash('sha256').update(bytes).digest('hex');
const filename=pdf417 ? 'pdf17-ext3-print-dispatch-pdf417.pdf' : 'pdf17-ext3-print-dispatch-qr.pdf';
const token=pdf417 ? 'PORT-REGISTER-417' : 'DISPATCH-2026-014';
const source='https://web.archive.org/web/20220306152229/https://www.adobe.com/content/dam/acom/en/devnet/pdf/adobe_supplement_iso32000.pdf';
const fixture=join(fixtures,filename);
const manifest=join(fixtures,'manifest.json');

function generate() {
    const objects=[];
    const add=value=>{
        const ref={kind:'ref',objectNumber:objects.length+1,generationNumber:0};
        objects.push({ref,value}); return ref;
    };
    const put=(ref,value)=>{objects[ref.objectNumber-1].value=value;};
    const stream=(data,entries={})=>add({kind:'stream',dict:dict(entries),data:Buffer.from(data,'latin1')});
    const root=add(null),pages=add(null),page=add(null);
    const font=add(dict({Type:name('Font'),Subtype:name('Type1'),BaseFont:name('Helvetica'),Encoding:name('WinAnsiEncoding')}));
    const resources=dict({Font:dict({F1:font,Helv:font})});
    const words=(label,x,y,size)=>`BT /F1 ${size} Tf ${x} ${y} Td (${label}) Tj ET\n`;
    const form=(data,width,height)=>stream(data,{Type:name('XObject'),Subtype:name('Form'),BBox:[0,0,width,height],Resources:resources});
    const symbol=pdf417 ? {width:164,height:144,step:0.96,rows:11,columns:5} : {width:144,height:144,step:4.32};
    let modules;
    if (pdf417) {
        const encoder=process.env.MOKREW_PDF417_TOOL;
        assert.ok(encoder,'Compile barcode.swift and set MOKREW_PDF417_TOOL');
        modules=JSON.parse(execFileSync(encoder,['generate',token,String(symbol.rows),String(symbol.columns)]));
        // A full-width PDF417 has 69 framing modules and 17 per data column.
        assert.equal(modules[2].length,69+17*symbol.columns+4);
        assert.equal(modules.length,3*symbol.rows+4);
    } else {
        const code=qrcode.create(token,{version:2,errorCorrectionLevel:'M'});
        modules=Array.from({length:code.modules.size},(_,row)=>
            Array.from({length:code.modules.size},(_,column)=>code.modules.get(row,column)?'1':'0').join(''));
    }
    const {width,height,step}=symbol;
    const xInset=(width-modules[0].length*step)/2;
    const yInset=(height-modules.length*step)/2;
    const boxes=[`1 g 0 0 ${width} ${height} re f\n0 g\n`];
    for (const [row,values] of modules.entries()) {
        for (let column=0;column<values.length;column++) {
            if (values[column]==='1') {
                boxes.push(`${(xInset+column*step).toFixed(2)} ${(yInset+(modules.length-1-row)*step).toFixed(2)} ${step} ${step} re\n`);
            }
        }
    }
    const barcode=form(boxes.join('')+'f\n',width,height);
    const note=form('.94 .96 .98 rg 0 0 260 32 re f .09 .15 .19 rg '+words('North packing desk',11,11,10),260,32);
    const pmd=add(dict({Type:name('PaperMetaData'),Version:1,Resolution:300,Caption:'Paper dispatch identifier',
        Symbology:name(pdf417?'PDF417':'QRCode'),Width:width/72,Height:height/72,XSymWidth:pdf417?4:18,
        YSymHeight:pdf417?12:18,ECC:pdf417?2:1,
        ...(pdf417 ? {nCodeWordRow:symbol.columns,nCodeWordCol:symbol.rows} : {})}));
    const widget=(id,rect,appearance,value,others)=>add(dict({Type:name('Annot'),Subtype:name('Widget'),FT:name('Tx'),
        T:id,P:page,F:4,V:value,Rect:rect,AP:dict({N:appearance}),DA:'/Helv 10 Tf 0 g',...others}));
    const dispatch=widget('shipment-code',[28,76,28+width,220],barcode,token,{Ff:1,DataPrep:0,PMD:pmd});
    const station=widget('dispatch-note',[198,127,458,159],note,'North packing desk',{});
    const acroForm=add(dict({Fields:[dispatch,station],DR:resources,DA:'/Helv 10 Tf 0 g'}));
    const contents=stream('.97 .98 .99 rg 0 0 520 324 re f .09 .17 .22 rg '+
        words('Paper dispatch registration',28,278,21)+words(pdf417?'Legacy PDF417-enabled form':'Legacy QR-enabled form',28,257,10)+
        words('Scan the identifier with an offline reader.',198,196,11)+words('Print desk reference',198,168,9)+
        words(token,32,60,10)+words('The editable desk note is independent of the preprinted identifier.',28,28,9));
    put(page,dict({Type:name('Page'),Parent:pages,MediaBox:[0,0,520,324],Resources:resources,Contents:contents,Annots:[dispatch,station]}));
    put(pages,dict({Type:name('Pages'),Count:1,Kids:[page]}));
    put(root,dict({Type:name('Catalog'),Pages:pages,Lang:'en-US',
        Extensions:dict({ADBE:dict({Type:name('DeveloperExtensions'),BaseVersion:name('1.7'),ExtensionLevel:3})}),
        AcroForm:acroForm}));
    const title=add(dict({Title:'Paper dispatch registration',Creator:'mokrew test1'}));
    const bytes=writePdfWithFullCrossReference(objects,{Root:root,Info:title},'1.7');
    mkdirSync(fixtures,{recursive:true});
    writeFileSync(fixture,bytes);
    writeFileSync(manifest,JSON.stringify({filename,sha256:digest(bytes),version:'1.7',adobeExtension:3,encodedText:token,
        moduleCount:modules[0].length,...(pdf417 ? {dataRows:symbol.rows,dataColumns:symbol.columns} : {}),
        specification:{source,table:'8.39b'}},null,2)+'\n');
}

async function verify() {
    const decoder=pdf417 ? process.env.MOKREW_PDF417_TOOL : process.env.MOKREW_QR_DECODER;
    assert.ok(decoder,'Set the appropriate offline decoder executable.');
    mkdirSync(output,{recursive:true});
    const expected=JSON.parse(readFileSync(manifest,'utf8'));
    const original=readFileSync(fixture);
    assert.equal(digest(original),expected.sha256);
    const session=createPdf2DocumentSession(fixture,original);
    assert.equal(session.apply({kind:'pdf.setFormFieldValue',fieldName:'dispatch-note',value:'South packing desk'}).changed,true);
    assert.equal(session.undo(),true);
    assert.equal(session.redo(),true);
    const saved=Buffer.from(session.save());
    session.close();
    const reopened=join(output,'native-reopened.pdf');
    writeFileSync(reopened,saved);
    assert.deepEqual(saved.subarray(0,original.length),original);
    const state=bytes=>{
        const model=parsePdfDocumentModel(bytes);
        const extensions=model.resolve(model.catalog.entries.Extensions);
        const [qr,note]=model.resolve(model.getPages()[0].dict.entries.Annots).map(ref=>model.resolve(ref).entries);
        const config=model.resolve(qr.PMD);
        const artwork=model.resolve(model.resolve(qr.AP).entries.N);
        return {version:model.header.version,level:model.resolve(extensions.entries.ADBE).entries.ExtensionLevel,
            qrValue:qr.V,qrProperties:config.entries,artwork:digest(artwork.data),note:note.V};
    };
    const before=state(original),after=state(saved);
    assert.equal(before.version,'1.7');
    assert.equal(before.level,3);
    assert.equal(before.qrValue,token);
    if (pdf417) {
        assert.equal(before.qrProperties.nCodeWordRow,expected.dataColumns);
        assert.equal(before.qrProperties.nCodeWordCol,expected.dataRows);
        assert.equal(before.qrProperties.YSymHeight/before.qrProperties.XSymWidth,3);
    }
    assert.equal(before.note,'North packing desk');
    assert.deepEqual(after,{...before,note:'South packing desk'});
    const environmentBonds={requireById:id=>({
        'mokrew.trait.environment.filesystem':{existsSync,readFileSync},
        'mokrew.trait.environment.module':{createRequire},
    }[id])};
    const browserRuntime={window:{Image,DOMException,DOMMatrix},document:{createElement:()=>createCanvas(1,1)}};
    const proofs=[];
    for (const [phase,path,bytes] of [['original',fixture,original],['reopened',reopened,saved]]) {
        const source=createPdfPreviewDocumentSource(path,bytes,{environmentBonds});
        const snapshot=await source.createPreviewSnapshot(id=>id,{pageOffset:0,pageLimit:1});
        const canvas=createCanvas(1,1);
        await renderPdfPageToCanvas({canvas,page:snapshot.pages[0],renderResources:snapshot.renderResources,scale:2,browserRuntime});
        const echo=canvas.toBuffer('image/png');
        const poppler=execFileSync('pdftoppm',['-r','144','-f','1','-l','1','-singlefile','-png',path],
            {timeout:15000,maxBuffer:8*1024*1024,stdio:['ignore','pipe','pipe']});
        for (const [engine,png] of [['echo',echo],['poppler',poppler]]) {
            const image=join(output,phase+'-'+engine+'.png');
            writeFileSync(image,png);
            const decoded=execFileSync(decoder,pdf417?['decode',image]:[image],{timeout:15000,encoding:'utf8'}).trim();
            assert.equal(decoded,token);
            proofs.push({phase,engine,sha256:digest(png),decoded});
        }
    }
    assert.deepEqual(readFileSync(fixture),original);
    const result={originalSha256:digest(original),reopenedSha256:digest(saved),version:'1.7',extensionLevel:3,
        unchangedVectorAppearance:before.artwork,updatedNote:after.note,proofs};
    writeFileSync(join(output,'results.json'),JSON.stringify(result,null,2)+'\n');
    const treeLock=readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim();
    writeFileSync(join(output,'roundtrip.json'),JSON.stringify({summary:{treeLock,files:1,verified:1,unverified:0},
        results:[{source:fixture,sourceSha256:digest(original),reopened,reopenedSha256:digest(saved),
            pages:1,version:'1.7',status:'verified',edit:'pdf.setFormFieldValue',proofs}]},null,2)+'\n');
    console.log(JSON.stringify(result));
}

if (action==='generate') generate();
else if (action==='verify') await verify();
else throw new Error('Use generate or verify.');
