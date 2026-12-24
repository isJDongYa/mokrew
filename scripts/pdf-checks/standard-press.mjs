/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
import {test} from 'node:test';
import {verify} from './support/standard-verify.mjs';
import {compareInks, renderInkComparison} from './support/ink-comparison.mjs';
import {installed} from '../document-check.mjs';
import assert from 'node:assert/strict';
import {readFileSync, writeFileSync, existsSync} from 'node:fs';
import {join} from 'node:path';
import {canvas} from './support/raster.mjs';
const { createCanvas,DOMMatrix,Image,loadImage } = canvas;
import {engine, out, save, sha, sample} from './support/runtime.mjs';
import {strict, ref, obj, dict, name, entries, patch, apply, candidate, exercise} from './support/standard-session.mjs';
import {raster} from './support/raster.mjs';

const {inspectSelectedPdfProfile:inspect}=await engine('document/pdfSelectedProfileInspection');
const {writePdfWithFullCrossReference:fresh}=await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const {create}=await installed('growth.document.pdf/dist/format.js');
const stream=(text,props={})=>{
    const data=Buffer.from(text,'latin1');
    return {kind:'stream',dict:dict({...props,Length:data.length}),data};
};
function testCopy(number,version,edition,change){
    return candidate(number,bytes=>{
        const a=strict(bytes);
        const staged=apply(a,{objects:change(a)});
        const nodes=[...staged.model.objects.values()].map(x=>obj(ref(x.objectNumber,x.generationNumber),x.value));
        nodes.push(obj(40,dict({Title:'Output condition',CreationDate:'D:20260101000000Z',
            ModDate:'D:20260102000000Z',GTS_PDFXVersion:edition,Trapped:name('False')})));
        return fresh(nodes,{Root:a.model.trailer.entries.Root,Info:ref(40)},version);
    });
}
const set={operation:'setMetadata',values:{Title:'Press test after review'}};
const results={};
const check=(r,code)=>[...r.checks,...r.pressChecks].find(c=>c.code==='pdfx-'+code);
async function trial(id,source,edition,verify){
    exercise(id,source,set,a=>{
        const pages=a.model.getPages().map(p=>[p.pageNumber,p.trimBox,p.bleedBox]);
        return {title:a.model.resolve(a.model.trailer.entries.Info)?.entries?.Title,pages};
    });
    const records=[];
    for(const suffix of ['in','out']){
        const path=join(out,id+'-'+suffix+'.pdf'),bytes=readFileSync(path),a=strict(bytes);
        const r=await inspect(a.model,edition);
        assert.equal(r.edition,edition);
        records.push({report:r,observed:await verify(r,a,path,bytes)});
    }
    assert.deepEqual(records[0],records[1]);
    save(id+'-press',records);
    results[id]={source:source.file,sha256:sha(source.bytes),edition};
    console.log(id,JSON.stringify(records[0].observed).slice(0,250));
}
async function pixels(bytes,width,height,locations){
    const image=await loadImage(bytes);
    const ctx=createCanvas(image.width,image.height).getContext('2d');
    ctx.drawImage(image,0,0);
    return locations.map(([x,y])=>[...ctx.getImageData(Math.floor(x*image.width/width),Math.floor((height-y)*image.height/height),1,1).data]);
}
async function proof(path,bytes,options,points,width=420,height=300){
    const driver=create({context:async()=>({createCanvas,DOMMatrix,Image})},{existsSync,readFileSync},{spawn(){throw Error('No external renderers')}});
    await driver.open({id:'source',name:path,bytes,history:[],cursor:0,cleanCursor:0});
    try {
        const result=await driver.project('source',{view:'output-proof',...options});
        const png=Buffer.from(result.image,'base64');
        assert.equal(result.profile.id,options.outputIntent);
        writeFileSync(path+'-'+options.page+'-'+(options.colorant??'proof')+'.png',png);
        return {colors:await pixels(png,width,height,points),plates:result.colorants,hash:sha(png)};
    } finally {await driver.release()}
}
const trim=[12,12,298,178],bleed=[7,7,303,183];
const boxes={TrimBox:trim,BleedBox:bleed};
for(const year of [2001,2003])for(const bad of [false,true]){
    const edition='PDF/X-1a:'+year;
    const source=testCopy(78,year===2001?'1.3':'1.4',edition,a=>[
        patch(a,3,boxes),
        obj(4,stream('q 1 0 0 rg Q 0 0 1 0 k 30 45 250 100 re f\nq '+(bad?'1 0 0 rg':'0 1 0 0 k')+' 40 80 35 36 re f Q')),
    ]);
    await trial('S06-021-'+year+(bad?'-rgb':'-control'),source,edition,async(r,a)=>{
        assert.equal(check(r,'version-limit').passed,true);
        if(year===2003)assert.equal(check(await inspect(a.model,'PDF/X-1a:2001'),'version-limit').passed,false);
        const rule=check(r,'painted-color');
        assert.equal(check(r,'output-coverage').passed,true);
        assert.equal(rule.passed,!bad);
        const operations=r.press.pages[0].paints;
        assert.equal(operations.length,2);
        assert.equal(operations[0].color.family,'DeviceCMYK');
        const second=operations[1];
        assert.equal(second.color.family,bad?'DeviceRGB':'DeviceCMYK');
        assert.equal(second.stream,'4:0');
        assert.equal(second.operator,'f');
        assert.equal(second.page,1);
        assert.ok(second.span.start>0);
        if(bad)assert.equal(rule.objects.length,1);
        return {version:a.model.header.version,rule};
    });
}
const rgbBoxes={TrimBox:[10,10,410,290],BleedBox:[4,4,416,296]};
const imageSource=testCopy(66,'1.4','PDF/X-3:2003',a=>{
    const image=a.model.resolve(ref(14));
    return [patch(a,1,{OutputIntents:[ref(8)]}),patch(a,3,rgbBoxes),
        patch(a,2,{Kids:[ref(3)],Count:1}),
        obj(14,{...image,dict:dict({...image.dict.entries,ColorSpace:[name('ICCBased'),ref(12)]})})];
});
const patches=[[100,170],[290,170]];
await trial('S06-022-image',imageSource,'PDF/X-3:2003',async(r,a,path,bytes)=>{
    const page=r.press.pages[0];
    const image=page.paints.find(x=>x.kind==='image');
    assert.equal(image.object,'14:0');
    assert.equal(image.color.profile.ref,'12:0');
    assert.equal(image.color.profile.valid,true);
    assert.ok(r.press.intents[0].condition);
    assert.equal(r.press.intents[0].icc.ref,'11:0');
    assert.notEqual(image.color.profile.hash,r.press.intents[0].icc.hash);
    assert.equal(check(r,'painted-color').passed,true);
    const sample=await proof(path,bytes,{page:1,outputIntent:page.target},patches);
    assert.ok(Math.abs(sample.colors[0][0]-sample.colors[1][0])>40);
    return sample;
});
const alphaSource=testCopy(78,'1.6','PDF/X-4',a=>[
    patch(a,3,boxes),patch(a,6,{ca:.5}),
    obj(4,stream('0 0 1 0 k 30 45 250 100 re f\nq /One gs /Spot cs 1 scn 173 65 49 48 re f Q')),
]);
await trial('S06-023-spot',alphaSource,'PDF/X-4',async(r,a,path,bytes)=>{
    const page=r.press.pages[0];
    assert.equal(page.transparency.containsTransparency,true);
    assert.equal(r.press.intents[0].icc.color,'CMYK');
    assert.equal(check(r,'painted-color').passed,true);
    const spots=page.paints[1].color.inks;
    assert.deepEqual(spots,['EchoMagentaInk']);
    const variants={};
    for(const colorant of [undefined,'Cyan','Magenta','Yellow','Black',...spots]){
        const result=await proof(path,bytes,{page:1,outputIntent:page.target,overprint:true,colorant},
            [[45,55],[187,88]],310,190);
        variants[colorant??'composite']=result.colors;
    }
    const composite=variants.composite;
    assert.deepEqual(composite[0].slice(0,3),[255,255,0]);
    assert.ok(Math.abs(composite[1][1]-128)<=1 && composite[1][0]===255 && composite[1][2]===0);
    for(const key of ['Cyan','Magenta','Black']) assert.ok(variants[key].every(pixel=>pixel[0]===255));
    assert.ok(variants.Yellow.every(pixel=>pixel[0]===0));
    assert.ok(variants.EchoMagentaInk[0][0]===255 && Math.abs(variants.EchoMagentaInk[1][0]-128)<=1);
    if (compareInks) await renderInkComparison(path,path,['Cyan','Magenta','Yellow','Black',...spots],true);
    return variants;
});
const external='comparison-43-external-press-identifiers.pdf';
const fileBytes=sample(external);
await trial('S06-024-external',{file:external,bytes:fileBytes,original:sha(fileBytes)},'PDF/X-4p',(r,a)=>{
    assert.equal(check(r,'output-profile-source').passed,true);
    assert.equal(check(r,'output-referenced-icc').passed,null);
    const unavailable=check(r,'dependencies');
    assert.equal(unavailable.passed,false);
    assert.equal(unavailable.objects.length,2);
    assert.equal(r.press.intents[0].icc,undefined);
    return unavailable;
});
const refGraphic=testCopy(78,'1.6','PDF/X-5g',a=>[
    patch(a,3,{...boxes,Resources:dict({XObject:dict({Proxy:ref(10)})})}),
    obj(4,stream('q 1 0 0 1 35 55 cm /Proxy Do Q')),
    obj(10,stream('0 0 0 .25 k 0 0 40 40 re f',
        {Type:name('XObject'),Subtype:name('Form'),Resources:dict({}),BBox:[0,0,40,40],
        Ref:dict({F:dict({Type:name('Filespec'),F:'missing-press-graphic.pdf'}),Page:0})})),
]);
await trial('S06-025-reference',refGraphic,'PDF/X-5g',r=>{
    const missing=check(r,'dependencies');
    assert.equal(missing.passed,false);
    const [link]=r.press.pages[0].references;
    assert.equal(link.file,'missing-press-graphic.pdf');
    assert.equal(link.targetPage,0);
    assert.equal(link.embedded,false);
    assert.equal(link.object,'10:0');
    return link;
});
await trial('S06-027-page',candidate(66),'PDF/X-6:2020',async(r,a,path,bytes)=>{
    assert.equal(check(r,'output-coverage').passed,true);
    assert.deepEqual(r.profiles.map(p=>p.pages),[[1],[2]]);
    const result=[];
    for(const {page,target} of r.press.pages){
        const pair=await proof(path,bytes,{page,outputIntent:target},patches);
        result.push(pair.colors);
    }
    assert.ok(result[0][0].some((v,i)=>Math.abs(v-result[1][0][i])>10));
    const old=await inspect(a.model,'PDF/X-4');
    assert.deepEqual(check(old,'output-coverage').objects,['2']);
    return result;
});
const expectedInks=['Cyan','Magenta','Yellow','Black','Orange'];
const profileFile = join(out, 'five-inks.icc');
verify('press-profile', profileFile);
const icc = readFileSync(profileFile);
for(const variant of ['declared','swapped','renamed']){
    const order=[...expectedInks];
    if(variant==='swapped')[order[3],order[4]]=[order[4],order[3]];
    if(variant==='renamed')order[4]='Coral';
    const press=testCopy(78,'1.6','PDF/X-5n',a=>{
        const ink=[name('DeviceN'),order.map(name),name('DeviceCMYK'),ref(10)];
        return [patch(a,3,{...boxes,Resources:dict({ColorSpace:dict({Press:ink})})}),
            obj(4,stream('/Press cs 0 0 0 0 0.6 scn 30 35 180 95 re f')),
            obj(8,stream(icc,{N:5})),patch(a,9,{OutputConditionIdentifier:'Process and orange'}),
            obj(10,stream(Buffer.from(Array.from({length:32},(_,i)=>{
                const [c,m,y,k,o]=[0,1,2,3,4].map(shift=>(i>>shift)&1);
                return [255*c,Math.min(255,255*m+128*o),255*Math.min(1,y+o),255*k];
            }).flat()),{FunctionType:0,Size:Array(5).fill(2),BitsPerSample:8,
                Domain:Array(5).fill([0,1]).flat(),Range:Array(4).fill([0,1]).flat()}))];
    });
    await trial('S06-026-'+variant,press,'PDF/X-5n',r=>{
        const target=r.press.intents[0].icc;
        assert.equal(target.color,'5CLR');
        assert.equal(target.valid,true);
        assert.deepEqual(target.names,expectedInks);
        assert.deepEqual(r.press.pages[0].paints[0].color.inks,order);
        assert.equal(check(r,'inks').passed,variant==='declared');
        return {order,target:target.names,location:check(r,'inks').objects};
    });
}
for(const variant of ['aligned','undersized','misplaced']){
    const sheet=testCopy(78,'1.6','PDF/X-4',a=>{
        const x=variant==='misplaced'?52:26;
        const mark=rect=>dict({Type:name('Annot'),Subtype:name('PrinterMark'),MN:name('CropMarks'),P:ref(3),F:4,
            Rect:rect,AP:dict({N:ref(11)})});
        return [patch(a,3,{TrimBox:[32,32,278,158],BleedBox:variant==='undersized'?[36,26,284,164]:[26,26,284,164],Annots:[ref(10),ref(12)]}),
            obj(4,stream('1 0 0 0 k 26 26 258 138 re f\n0 0 1 0 k 32 32 246 126 re f')),
            obj(10,mark([x,8,x+12,18])),
            obj(11,stream('/Artifact BMC 0 g 5 0 2 10 re f EMC',{Type:name('XObject'),Subtype:name('Form'),BBox:[0,0,12,10],Resources:dict({})})),
            obj(12,mark([272,172,284,182]))];
    });
    await trial('S06-028-'+variant,sheet,'PDF/X-4:2010',async(r,a,path)=>{
        const page=r.press.pages[0];
        assert.equal(check(r,'boundaries').passed,variant!=='undersized');
        assert.equal(check(r,'printer-marks').passed,variant!=='misplaced');
        assert.equal(page.marks.length,2);
        const image=await raster(path,a,1,2);
        writeFileSync(path+'.png',image);
        const values=await pixels(image,310,190,[[25,99],[28,99],[35,99],[32,12],[278,177]]);
        assert.equal(values[0][3],0);
        assert.ok(values[1][0]<values[1][2] && values[2][0]>values[2][2]);
        assert.equal(values[3][3],variant==='misplaced'?0:255);
        assert.deepEqual(values[4],[0,0,0,255]);
        return {pixels:values,hash:sha(image)};
    });
}
save('press-results',results);

test('S06 press files, images, external output conditions and plates', {skip: !compareInks}, () => verify('press', out));
