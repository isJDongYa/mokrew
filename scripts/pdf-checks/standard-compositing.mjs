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
import assert from 'node:assert/strict';
import {join} from 'node:path';
import {readFileSync, writeFileSync} from 'node:fs';
import {execFileSync} from 'node:child_process';
import {canvas} from './support/raster.mjs';
const { createCanvas,loadImage } = canvas;
import {engine, compile, out, save, sha} from './support/runtime.mjs';
import {raster} from './support/raster.mjs';
import {apply, ref, dict, obj, name, patch, strict, entries, candidate, exercise} from './support/standard-session.mjs';

const {readPdfAstContentStream:content,replacePdfContentStreamAstNodes:replace}=await engine('document/pdfDocumentAst');
const {parsePdfContentStreamAst:program}=await engine('content/pdfContentStream');
const blue=[30,90,190],amber=[224,170,95],white=[255,255,255];
const blend=(bg,src,a)=>bg.map((v,i)=>Math.round(v*(1-a)+src[i]*a));
const same=(a,b)=>Math.max(...b.map((v,i)=>Math.abs(a[i]-v)))<=3;
const source=(a,n)=>a.model.resolve(ref(n));
function update(ast,n,text){
    const nodes=program(Buffer.from(text,'ascii')).nodes;
    return {ref:ref(n),ast:replace(content(ast,ref(n)),nodes)};
}
function formGroup(ast,n,values,resources){
    const s=source(ast,n),fields=s.dict.entries;
    return obj(n,{...s,dict:dict({...fields,Group:dict({...fields.Group.entries,...values}),
        ...(resources?{Resources:resources}:{})})});
}
const scenes=[
    {code:'S03-009',file:56,page:1,key:11,fixtures:['isolated','shared'],
        make(a,on){
            const text=source(a,11).data.toString().replace('/Multiply gs','/Multiply gs /Half gs');
            return {objects:[formGroup(a,11,{I:on})],contentStreams:[update(a,11,text)]};
        },
        anchors(on){
            const color=on?blue:blue.map((v,i)=>v*amber[i]/255);
            return [[175,81,blend(amber,color,.5)],[149,88,amber],[307,81,[26,60,71]]];
        }},
    {code:'S03-010',file:75,page:5,key:6,fixtures:['knockout','normal'],
        make(a,on){
            const group=dict({S:name('Transparency'),I:true,K:on,CS:name('DeviceRGB')});
            const data=Buffer.from('1 0 0 rg 30 36 110 88 re f\n/Half gs 0 0 1 rg 80 36 105 88 re f\n');
            const nested=obj(41,{kind:'stream',dict:dict({Type:name('XObject'),Subtype:name('Form'),Group:group,
                BBox:[0,0,224,160],Resources:dict({ExtGState:dict({Half:ref(3)})})}),data});
            const outer=formGroup(a,6,{},dict({XObject:dict({Nested:ref(41)})}));
            return {objects:[outer,nested],contentStreams:[update(a,6,'0 1 0 rg /Nested Do 190 36 24 88 re f')]};
        },
        anchors(on){
            return [[45,80,[255,0,0]],[105,80,on?[128,128,255]:[128,0,128]],
                [165,80,[128,128,255]],[202,80,[0,255,0]],[222,80,white]];
        }},
    {code:'S03-012',file:56,page:1,key:18,fixtures:['luminosity','alpha'],
        make(a,on){
            const mask=entries(a,18).SMask.entries;
            return {objects:on?[]:[patch(a,18,{SMask:dict({...mask,S:name('Alpha')})})]};
        },
        anchors(on){
            return [18,44,72,104].map((x,i)=>[396+x,182,blend(white,blue,(on?[.30,.59,.11,.25]:[1,1,1,0])[i])]);
        }},
];
async function pixels(bytes){
    const image=await loadImage(bytes);
    const ctx=createCanvas(image.width,image.height).getContext('2d');
    ctx.drawImage(image,0,0);
    return (x,y)=>[...ctx.getImageData(x*2,y*2,1,1).data];
}
for(const scene of scenes){
    for(const [index,label] of scene.fixtures.entries()){
        const on=index===0,id=scene.code+'-'+label;
        exercise(id,candidate(scene.file,b=>{
            const a=strict(b);
            return compile(apply(a,scene.make(a,on)));
        }),{operation:'appendText',pageNumber:2,text:'Saved state',x:7,y:6,fontSize:5},a=>{
            const s=source(a,scene.key);
            const attributes=s.dict?.entries??s.entries;
            if(scene.key===6)assert.equal(source(a,41).dict.entries.Group.entries.K,on);
            if(scene.key===11)assert.equal(attributes.Group.entries.I,on);
            if(scene.key===18)assert.equal(attributes.SMask.entries.S.value,on?'Luminosity':'Alpha');
            return {attributes,contents:a.model.getPages()[1].dict.entries.Contents};
        });
        const proofs=[];
        for(const suffix of ['in','out']){
            const path=join(out,id+'-'+suffix+'.pdf'),b=readFileSync(path);
            const native=await raster(path,strict(b),scene.page,2);
            writeFileSync(path+'.png',native);
            execFileSync(process.env.MOKREW_TEST_PDFTOPPM ?? 'pdftoppm',['-f',String(scene.page),'-l',String(scene.page),'-singlefile','-r','144','-png',path,path+'-comparison']);
            const sample=await pixels(native);
            const check=await pixels(path+'-comparison.png');
            // The independent renderers disagree on the knockout pixel in the nested case.
            let secondary;
            if(scene.key===6 && process.env.MOKREW_MUTOOL){
                execFileSync(process.env.MOKREW_MUTOOL,['draw','-q','-F','png','-r','144','-o',path+'-secondary.png',path,String(scene.page)]);
                secondary=await pixels(path+'-secondary.png');
            }
            const samples=scene.anchors(on).map(([x,y,expected])=>({x,y,expected,native:sample(x,y),external:check(x,y),secondary:secondary?.(x,y)}));
            for(const v of samples){
                if(scene.key!==6 || !on || v.x!==105)assert.ok(same(v.external,v.expected));
                if(secondary)assert.ok(same(v.secondary,v.expected));
            }
            proofs.push({hash:sha(native),samples});
            console.log(id,suffix,JSON.stringify(samples));
            assert.ok(samples.every(v=>v.native[3]===255&&same(v.native,v.expected)));
        }
        assert.deepEqual(proofs[0],proofs[1]);
        save(id+'-pixels',proofs);
    }
}
