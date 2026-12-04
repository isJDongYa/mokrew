import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { createCanvas, DOMMatrix, Image } from '@napi-rs/canvas';

const [action, fixtureArgument, outputArgument] = process.argv.slice(2);
const fixtures = resolve(fixtureArgument ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pdf/arlington-authored-dpart-attachment');
const output = resolve(outputArgument ?? 'dist/test-results/pdf-arlington-dpart-attachment');
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const packageRoot = join(tree,'node_modules/@mokrew/growth.document.pdf/dist');
const load = path => import(pathToFileURL(join(packageRoot,path)).href);
const { create:pdfFormat } = await load('format.js');
const { parsePdfDocumentModel } = await load('engine/pdfRuntime/document/pdfDocumentModel.js');
const { writePdfWithFullCrossReference } = await load('engine/pdfRuntime/document/pdfIncrementalUpdate.js');

const name = value=>({kind:'name',value});
const dict = entries=>({kind:'dict',entries});
const stream = (data,entries={})=>({kind:'stream',data:Buffer.from(data,'latin1'),dict:dict(entries)});
const digest = bytes=>createHash('sha256').update(bytes).digest('hex');
const source = join(fixtures,'pdf20-distribution-parts-with-csv.pdf');
const manifest = join(fixtures,'manifest.json');
const filename = 'route-distribution.csv';
const data = Buffer.from('desk,route,priority\nRiver,19,true\nBridge,21,false\n','ascii');
const changedData = Buffer.from('desk,route,priority\nRiver,19,false\nBridge,21,true\n','ascii');
const sourceChecksum = createHash('md5').update(data).digest();
const appended = 'Transféré au bureau River à 10:00';
const dataDate = 'D:20261203090000Z';
const changedDescription = 'River desk sorting priorities with transferred instructions';

function generate() {
    const objects = [];
    const add = value => {
        const ref={kind:'ref',objectNumber:objects.length+1,generationNumber:0};
        objects.push({ref,value});
        return ref;
    };
    const put=(ref,value)=>{ objects[ref.objectNumber-1].value=value; };
    const catalog=add(null), pages=add(null), root=add(null);
    const packet=add(null), first=add(null), second=add(null);
    const descriptor=add(dict({Type:name('FontDescriptor'),FontName:name('Courier'),Flags:33,FontBBox:[-23,-250,715,805],
        ItalicAngle:0,Ascent:629,Descent:-157,CapHeight:562,StemV:51}));
    const font=add(dict({Type:name('Font'),Subtype:name('Type1'),BaseFont:name('Courier'),Encoding:name('WinAnsiEncoding'),
        FirstChar:32,LastChar:126,Widths:Array(95).fill(600),FontDescriptor:descriptor}));
    const embedded=add(stream(data,{Type:name('EmbeddedFile'),Subtype:name('text/csv'),
        Params:dict({Size:data.length,ModDate:dataDate,CheckSum:{kind:'hex-bytes',data:sourceChecksum}})}));
    const filespec=add(dict({Type:name('Filespec'),F:filename,UF:filename,AFRelationship:name('Data'),
        Desc:'Route sorting priorities for the River desk',EF:dict({F:embedded,UF:embedded})}));
    const rows=[
        ['River distribution','Route 19 - receive and stage',first],
        ['Transfer instructions','Central sorting desk - assign station',second],
        ['Bridge distribution','Route 21 - receive and stage',second],
    ];
    const pageRefs=rows.map(([title, subtitle, part], index)=>{
        const contents=add(stream('.95 .97 .98 rg 0 0 480 272 re f .09 .17 .26 rg '+
            `BT /F1 25 Tf 28 223 Td (${title}) Tj /F1 13 Tf 0 -43 Td (${subtitle}) Tj 0 -44 Td (Distribution page ${index+1} of 3) Tj ET`));
        return add(dict({Type:name('Page'),Parent:pages,MediaBox:[0,0,480,272],Contents:contents,
            Resources:dict({Font:dict({F1:font})}),DPart:part}));
    });
    put(pages,dict({Type:name('Pages'),Kids:pageRefs,Count:pageRefs.length}));
    put(catalog,dict({Type:name('Catalog'),Pages:pages,DPartRoot:root}));
    put(root,dict({Type:name('DPartRoot'),DPartRootNode:packet,RecordLevel:1,NodeNameList:[name('Packet'),name('Desk')]}));
    put(packet,dict({Type:name('DPart'),Parent:root,DParts:[[first,second]],DPM:dict({Title:'Distribution instructions'})}));
    put(first,dict({Type:name('DPart'),Parent:packet,Start:pageRefs[0],End:pageRefs[0],
        DPM:dict({Station:'River',Route:19}),AF:[filespec]}));
    put(second,dict({Type:name('DPart'),Parent:packet,Start:pageRefs[1],End:pageRefs[2],
        DPM:dict({Station:'Bridge',Route:21})}));
    const info=add(dict({Title:'Distribution instructions'}));
    const identifier={kind:'hex-bytes',data:Buffer.from(digest(data).slice(0,32),'hex')};
    const bytes=writePdfWithFullCrossReference(objects,{Root:catalog,Info:info,ID:[identifier,identifier]},'2.0');
    mkdirSync(fixtures,{recursive:true});
    writeFileSync(source,bytes);
    writeFileSync(manifest,JSON.stringify({sha256:digest(bytes),version:'2.0',pages:3,keys:['DPart.AF','DPartRoot.NodeNameList'],
        standard:'ISO 32000-2:2020, clauses 14.12 and 14.13, Tables 408 and 409',
        errata:'https://pdf-issues.pdfa.org/32000-2-2020/clause14.html'},null,2)+'\n');
}

async function read(driver,id,expected) {
    const snapshot=await driver.project(id,{page:1});
    const [file]=snapshot.attachments;
    assert.equal(snapshot.attachments.length,1);
    assert.equal(file.filename,filename);
    assert.equal(file.association,'Data');
    assert.deepEqual(file.associations.map(({scope,ownerType})=>[scope,ownerType]),[['object','DPart']]);
    assert.deepEqual(Buffer.from((await driver.asset(id,file.resourceId)).bytes),expected);
    return file;
}

function inspect(bytes) {
    const pdf=parsePdfDocumentModel(bytes);
    assert.equal(pdf.header.version,'2.0');
    assert.equal(pdf.catalog.entries.AF,undefined);
    assert.equal(pdf.catalog.entries.Names,undefined);
    const root=pdf.resolve(pdf.catalog.entries.DPartRoot).entries;
    assert.deepEqual(root.NodeNameList.map(item=>item.value),['Packet','Desk']);
    const [group]=pdf.resolve(root.DPartRootNode).entries.DParts;
    const entries=group.map(ref=>pdf.resolve(ref).entries);
    const file=pdf.resolve(entries[0].AF[0]).entries;
    const ef=pdf.resolve(file.EF).entries;
    const params=pdf.resolve(pdf.resolve(ef.UF).dict.entries.Params).entries;
    const pages=pdf.getPages();
    return {group,params,filespecRef:entries[0].AF[0],parts:entries.map(({Start,End})=>[Start.objectNumber,End.objectNumber]),
        pages:pages.map(({pageRef,dict})=>[pageRef.objectNumber,dict.entries.DPart.objectNumber])};
}

async function render(driver,id,path) {
    const records=[];
    for (let page=1; page<=3; page++) {
        const echo=(await driver.render(id,page,new AbortController().signal)).bytes;
        const poppler=execFileSync('pdftoppm',['-r','72','-f',String(page),'-l',String(page),'-singlefile','-png',path],{
            stdio:['ignore','pipe','pipe'],maxBuffer:8*1024*1024,timeout:15000,
        });
        assert.ok(echo.length>2500 && poppler.length>2500);
        records.push({page,echo:digest(echo),poppler:digest(poppler)});
    }
    return records;
}

async function verify() {
    mkdirSync(output,{recursive:true});
    const original=readFileSync(source);
    assert.equal(digest(original),JSON.parse(readFileSync(manifest,'utf8')).sha256);
    const driver=pdfFormat({context:async()=>({createCanvas,DOMMatrix,Image})},{existsSync,readFileSync},{});
    const filenameBefore='first-distribution.pdf', filenameAfter='reopened-distribution.pdf';
    const open=(id,bytes)=>driver.open({id,name:id,bytes,history:[],cursor:0,cleanCursor:0});
    try {
        await open(filenameBefore,original);
        const originalFile=await read(driver,filenameBefore,data);
        const before=inspect(original);
        const ranges=before.group.map(({objectNumber,generationNumber},index)=>({
            id:`dpart:${objectNumber}:${generationNumber}`,start:index===0?1:3,end:index===0?2:3,
        }));
        driver.apply(filenameBefore,{kind:'pdf.setDocumentPartRanges',ranges});
        driver.apply(filenameBefore,{kind:'pdf.updateAttachment',attachmentId:originalFile.id,
            description:changedDescription,dataBase64:changedData.toString('base64')});
        driver.apply(filenameBefore,{kind:'pdf.appendText',pageNumber:2,fontSize:14,x:28,y:47,text:appended});
        const reopened=Buffer.from(await driver.serialize(filenameBefore,false));
        assert.deepEqual(reopened.subarray(0,original.length),original);
        const reopenedPath=join(output,filenameAfter);
        writeFileSync(reopenedPath,reopened);
        await open(filenameAfter,reopened);
        const next=await read(driver,filenameAfter,changedData);
        const after=inspect(reopened);
        assert.equal(next.id,originalFile.id);
        assert.equal(next.description,changedDescription);
        assert.equal(before.params.ModDate,dataDate);
        assert.deepEqual(Buffer.from(before.params.CheckSum,'latin1'),sourceChecksum);
        assert.match(after.params.ModDate,/^D:[0-9]{14}Z$/u);
        assert.notEqual(after.params.ModDate,before.params.ModDate);
        assert.equal(after.params.CheckSum,undefined);
        assert.equal(after.params.Size,changedData.length);
        assert.deepEqual(next.associations,originalFile.associations);
        assert.deepEqual(after.filespecRef,before.filespecRef);
        assert.deepEqual(before.parts,[[before.pages[0][0],before.pages[0][0]],[before.pages[1][0],before.pages[2][0]]]);
        assert.deepEqual(after.parts,[[before.pages[0][0],before.pages[1][0]],[before.pages[2][0],before.pages[2][0]]]);
        assert.deepEqual(after.pages.map(([,part])=>part),[before.group[0].objectNumber,before.group[0].objectNumber,before.group[1].objectNumber]);
        const newPage=await driver.project(filenameAfter,{page:2});
        assert.match(newPage.pages[0].textItems.map(item=>item.text).join(' '),new RegExp(appended,'u'));
        const model=parsePdfDocumentModel(reopened);
        const font=model.resolve(model.resolve(model.getPages()[1].resources.entries.Font).entries.MokrewHelvetica).entries;
        assert.equal(font.FirstChar,32);
        assert.equal(font.LastChar,255);
        assert.equal(font.Widths.length,font.LastChar-font.FirstChar+1);
        for (const [char,width] of [["'",191],['`',333],['é',556],['à',556],['ÿ',500]]) {
            assert.equal(font.Widths[char.charCodeAt(0)-font.FirstChar],width);
        }
        assert.equal(font.FontDescriptor.kind,'ref');
        const descriptor=model.resolve(font.FontDescriptor).entries;
        assert.equal(descriptor.FontName.value,'Helvetica');
        assert.deepEqual(descriptor.FontBBox,[-166,-225,1000,931]);
        // Open the on-disk original as a fresh viewer so its render cannot use pending edits.
        await open('original-layout.pdf',original);
        const sourceRender=await render(driver,'original-layout.pdf',source);
        const reopenedRender=await render(driver,filenameAfter,reopenedPath);
        assert.deepEqual(reopenedRender[0],sourceRender[0]);
        assert.deepEqual(reopenedRender[2],sourceRender[2]);
        for (const engine of ['echo','poppler']) assert.notEqual(reopenedRender[1][engine],sourceRender[1][engine]);
        driver.apply(filenameAfter,{kind:'pdf.addAttachment',filename:'regenerated-index.csv',association:'Data',
            dataBase64:changedData.toString('base64')});
        const added=parsePdfDocumentModel(Buffer.from(await driver.serialize(filenameAfter,false)));
        const [specification]=added.resolve(added.catalog.entries.AF);
        const embedded=added.resolve(added.resolve(added.resolve(specification).entries.EF).entries.F);
        assert.equal(embedded.dict.entries.Subtype.value,'application/octet-stream');
        assert.match(added.resolve(embedded.dict.entries.Params).entries.ModDate,/^D:[0-9]{14}Z$/u);
        assert.deepEqual(readFileSync(source),original);
        const lock=join(tree,'tree-lock.sha256');
        const summary={treeLock:existsSync(lock)?readFileSync(lock,'utf8').trim():undefined,files:1,verified:1,unverified:0};
        const result={source,sourceSha256:digest(original),reopened:reopenedPath,reopenedSha256:digest(reopened),
            status:'verified',version:'2.0',pages:3,sourceRender,reopenedRender,ranges,attachmentScope:'DPart',
            attachmentSourceSha256:digest(data),attachmentReopenedSha256:digest(changedData),
            updatedModificationDate:after.params.ModDate};
        writeFileSync(join(output,'roundtrip.json'),JSON.stringify({summary,results:[result]},null,2)+'\n');
        console.log(JSON.stringify(summary));
    } finally { await driver.release(); }
}

if (action==='generate') generate();
else if (action==='verify') await verify();
else throw new Error('Use generate or verify.');
