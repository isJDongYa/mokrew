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
import {writeFileSync, readFileSync} from 'node:fs';
import {canvas} from './support/raster.mjs';
const { createCanvas,loadImage } = canvas;
import {engine, read, compile, out, sha, save} from './support/runtime.mjs';
import {strict, ref, obj, dict, name, apply, candidate, exercise} from './support/standard-session.mjs';
import {environmentBonds, raster} from './support/raster.mjs';
const {readPdfDocumentModel:view}=await engine('pdfEngine');
const source=candidate(58);
const imageHash=sha(strict(source.bytes).model.resolve(ref(9)).data);
for(const variant of ['valid','broken','mismatched-alternate','device']){
    const id='S03-007-'+variant;
    const bad=variant==='broken'||variant==='mismatched-alternate';
    const plain=variant==='device';
    const source=candidate(58,src=>{
        const a=strict(src);
        if(!bad&&!plain)return src;
        function alter(n,patch){
            const s=a.model.resolve(ref(n));
            return obj(n,{...s,dict:dict({...s.dict.entries,...patch})});
        }
        const changes=[alter(9,{ColorSpace:plain?name('DeviceRGB'):[name('ICCBased'),ref(8)]})];
        if(variant==='mismatched-alternate')changes.push(alter(8,{Alternate:name('DeviceGray')}));
        return compile(apply(a,{objects:changes}));
    });
    exercise(id,source,{operation:'setMetadata',values:{Title:'Image matrix'}},(a,changed)=>{
        const image=a.model.resolve(ref(9));
        assert.equal(sha(image.data),imageHash);
        const events=read(a,{scope:'text',page:1},{environmentBonds}).contentDiagnostics;
        const issue=events.find(x=>x.code==='pdf-color.icc-fallback'&&x.affected.some(y=>y.operator==='Do'));
        assert.equal(Boolean(issue),bad);
        if(bad){
            const doImage=issue.affected.find(x=>x.operator==='Do');
            assert.equal(doImage.intent,'Saturation');
            assert.equal(issue.affected.find(x=>x.operator==='f').intent,'RelativeColorimetric');
            assert.equal(issue.alternate,'DeviceRGB');
            assert.equal(issue.reason,'invalid-header');
            if(variant==='mismatched-alternate')assert.equal(issue.rejectedAlternate,'DeviceGray');
        }
        return {space:image.dict.entries.ColorSpace,issue,hash:imageHash,title:a.model.resolve(a.model.trailer.entries.Info)?.entries.Title};
    });
    const results=[];
    for(const suffix of ['in','out']){
        const path=join(out,id+'-'+suffix+'.pdf');
        const a=strict(readFileSync(path));
        const phases=[];
        for(const usage of ['View','Print']){
            const page=(await view(path,a.model,{environmentBonds,layers:{usage}})).pages[0];
            assert.equal(page.colorTarget.usage,usage);
            const {iccProfile:icc,renderingIntent,colorSpace}=page.images[0];
            assert.equal(renderingIntent,'Saturation');
            assert.equal(colorSpace,plain?'DeviceRGB':'ICCBased');
            if(plain)assert.equal(icc,undefined);
            else{
                assert.equal(icc.components,3);
                assert.equal(icc.ref,bad?'8:0':'6:0');
                assert.equal(icc.hasTransform,!bad);
                assert.equal(icc.alternate,'DeviceRGB');
                if(!bad)assert.equal(icc.space,'RGB');
                else assert.equal(icc.fallbackReason,'invalid-header');
            }
            phases.push({usage,icc,renderingIntent,colorSpace});
        }
        const bytes=await raster(path,a,1,1);
        writeFileSync(path+'.png',bytes);
        const image=await loadImage(bytes);
        const ctx=createCanvas(image.width,image.height).getContext('2d');
        ctx.drawImage(image,0,0);
        const pixel=[...ctx.getImageData(320,207,1,1).data];
        const expected=bad||plain?[179,115,61]:[206,87,151];
        assert.ok(expected.every((v,i)=>Math.abs(pixel[i]-v)<=3),JSON.stringify({pixel,expected}));
        results.push({phases,pixel,hash:sha(bytes)});
    }
    assert.deepEqual(results[0],results[1]);
    save(id+'-colors',results);
    console.log(variant,results[0].pixel);
}
