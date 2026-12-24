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
import {execFileSync} from 'node:child_process';
import {readFileSync, writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {canvas} from './support/raster.mjs';
const { createCanvas,loadImage } = canvas;
import {engine, compile, out, save, sha} from './support/runtime.mjs';
import {raster} from './support/raster.mjs';
import {apply, ref, entries, obj, patch, strict, candidate, exercise} from './support/standard-session.mjs';

const {createPdfPreviewDocumentSourceFromAst:project}=await engine('pdfEngine');
const command={operation:'appendText',pageNumber:1,x:25,y:319,fontSize:7,text:'Shade revision'};
const scale=3;
async function paint(id,suffix){
    const file=join(out,id+'-'+suffix+'.pdf');
    const ast=strict(readFileSync(file));
    const view=await project(file,ast).createPreviewSnapshot((_,id)=>id);
    const ops=view.pages[1].renderOps.filter(row=>row.type==='paintShading').map(op=>op.shading);
    const native=await raster(file,ast,2,scale);
    writeFileSync(file+'.png',native);
    const target=join(out,id+'-'+suffix+'-comparison');
    execFileSync(process.env.MOKREW_TEST_PDFTOPPM ?? 'pdftoppm',['-r',String(scale*72),'-png','-f','2','-l','2','-singlefile',file,target]);
    const read=async bytes=>{
        const image=await loadImage(bytes);
        assert.equal(image.width,528*scale);
        const ctx=createCanvas(image.width,image.height).getContext('2d');
        ctx.drawImage(image,0,0);
        const {data}=ctx.getImageData(0,0,image.width,image.height);
        return (x,y)=>{
            const i=4*(Math.floor(y*scale)*image.width+Math.floor(x*scale));
            return Array.from(data.slice(i,i+3));
        };
    };
    return {ops,scan:await read(native),reference:await read(target+'.png'),hash:sha(native)};
}
const error=(color,ref)=>Math.max(...color.map((v,i)=>Math.abs(v-ref[i])));
const near=(a,b,e=1e-7)=>assert.ok(error(a,b)<=e,JSON.stringify({a,b,e}));
const grey=x=>[x,x,x];
const greyPower=t=>grey(Math.round(255*Math.max(.1,Math.min(.5,t*t))));

for(const [id,domain,extend] of [
    ['S03-005',[.8,.2],[true,false]],['S03-005-right',[.8,.2],[false,true]],
    ['S03-005-both',[.8,.2],[true,true]],['S03-005-flat',[.5,.5],[true,true]]
]){
    exercise(id,candidate(41,src=>{
        const a=strict(src);
        return compile(apply(a,{objects:[patch(a,19,{Domain:domain,Extend:extend}),patch(a,20,{Domain:[1,0]})]}));
    }),command,(a,changed)=>{
        const {Domain,Extend,Function:fn}=entries(a,19);
        assert.deepEqual([Domain,Extend,fn],[domain,extend,ref(34)]);
        assert.deepEqual(entries(a,20).Domain,[1,0]);
        return {Domain,Extend,revisionPage:a.model.getPages()[0].dict.entries.Contents};
    });
    const results=[];
    for(const suffix of ['in','out']){
        const {ops,scan,hash,reference}=await paint(id,suffix);
        const [power,stitched]=ops.slice(3,5);
        assert.equal(power.kind,'axial');
        assert.deepEqual(power.extend,extend);
        const offsets=power.stops.map(s=>s.offset);
        assert.deepEqual(offsets,[...offsets].sort((x,y)=>x-y));
        assert.equal(offsets[0],0);
        assert.equal(offsets.at(-1),1);
        const samples=[];
        for(const x of [4,8,16,31,52,62,93,110,115.9,119]){
            const local=(Math.floor(x*scale)+.5)/scale;
            const p=(local-8)/108;
            const t=domain[0]+(domain[1]-domain[0])*Math.max(0,Math.min(1,p));
            const expected=(p<0&&!extend[0]||p>1&&!extend[1])?grey(255):greyPower(t);
            const actual=scan(x+396,75),external=reference(x+396,75);
            near(actual,expected,3);
            near(external,expected,3);
            samples.push({x,t,expected,actual,external});
        }
        const seam=stitched.stops.filter(s=>s.offset===.5);
        assert.equal(seam.length,2);
        near(seam[0].color,[0,.5,0]);
        near(seam[1].color,[.5,0,0]);
        near(scan(61,184),[0,126,0],4);
        near(scan(63,184),[125,0,0],4);
        results.push({hash,samples,seam});
    }
    assert.deepEqual(results[0],results[1]);
    save(id+'-anchors',results);
}

const id='S03-006';
exercise(id,candidate(41,src=>{
    const a=strict(src),stream=a.model.resolve(ref(22));
    const data=Buffer.concat([stream.data,Buffer.from([1,255,255,83,100,150])]);
    return compile(apply(a,{objects:[obj(22,{...stream,data})]}));
}),command,(a,changed)=>{
    const data=a.model.resolve(ref(22)).data;
    assert.equal(data.length,24);
    assert.equal(data[18],1);
    return {hash:sha(data),revisionPage:a.model.getPages()[0].dict.entries.Contents};
});
const results=[];
for(const suffix of ['in','out']){
    const {ops,scan,hash,reference}=await paint(id,suffix);
    const mesh=ops[6];
    assert.equal(mesh.kind,'mesh');
    const [first,next]=mesh.triangles;
    for(const key of ['points','colors'])assert.deepEqual(first[key].slice(1),next[key].slice(0,2));
    const samples=[];
    for(let step=3;step<98;step++){
        const t=step/100;
        const x=264+8+109*t,y=223-74+65*t;
        const expected=[50-20*t,210-110*t,70-30*t];
        const colors=[-1/scale,0,1/scale].map(d=>scan(x,y+d));
        for(const pixel of colors)near(pixel,expected,4);
        near(colors[0],colors[2],4);
        near(reference(x,y),expected,4);
        samples.push({step,colors,expected,reference:reference(x,y)});
    }
    results.push({hash,triangles:mesh.triangles,samples});
}
assert.deepEqual(results[0],results[1]);
save(id+'-anchors',results);
console.log('PASS reversed power and stitched functions and shared triangle edge');
