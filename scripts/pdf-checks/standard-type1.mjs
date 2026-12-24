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
import {after} from 'node:test';
import {verify} from './support/standard-verify.mjs';
import assert from 'node:assert/strict';
import {read, save, compile, out, sha} from './support/runtime.mjs';
import {strict, dict, name, patch, apply, entries, candidate, exercise} from './support/standard-session.mjs';
import {join} from 'node:path';
import {readFileSync, writeFileSync} from 'node:fs';
import {raster} from './support/raster.mjs';

const codes='TYPE ONE';
for(const [variant,glyph,text,reason] of [
    ['custom','B','ABCE ONE',undefined],
    ['missing','MissingCustom','A\uFFFDCE ONE','unmapped'],
    ['named','uni2603','A☃CE ONE','missing-glyph'],
]){
    const id='S03-018-'+variant;
    const input=candidate(63,bytes=>{
        const a=strict(bytes),Widths=[...entries(a,5).Widths];
        for(const [code,from] of [[84,65],[89,66],[80,67]])Widths[code]=Widths[from];
        const Encoding=dict({Type:name('Encoding'),BaseEncoding:name('WinAnsiEncoding'),
            Differences:[84,name('A'),89,name(glyph),80,name('C')]});
        return compile(apply(a,{objects:[patch(a,5,{Encoding,Widths})]}));
    });
    exercise(id,input,{operation:'setMetadata',values:{Title:'Encoded outline'}},a=>{
        const query=read(a,{scope:'text',glyphDetails:true,fontDiagnostics:true,page:1});
        const run=query.items[0];
        assert.equal(run.text,text);
        assert.equal(run.reason,reason);
        assert.equal(run.fontDiagnostics.unmapped,reason?1:0);
        assert.equal(run.fontDiagnostics.mapped,reason?7:8);
        assert.equal(query.items[1].text,'Harbor Glyphs');
        const issues=(query.contentDiagnostics??[]).filter(x=>x.code==='pdf-font.missing-glyph');
        assert.equal(issues.length,reason?1:0);
        if(reason){
            assert.equal(run.readOnly,true);
            const issue=issues[0];
            assert.equal(issue.pageNumber,1);
            assert.deepEqual(issue.streamReference,[10,0]);
            assert.equal(issue.operatorIndex,run.contentSource.operatorIndex);
            assert.equal(issue.sourceSpan.start,run.contentSource.start);
            assert.equal(issue.glyphName,glyph);
            assert.equal(issue.sourceHex,'59');
            assert.equal(issue.byteOffset,1);
        }
        const glyphs=run.sourceCodes.map((code,i)=>{
            const index=codes.charCodeAt(i);
            const g=run.glyphs[i],advance=entries(a,5).Widths[index]*49/1000;
            const missing=reason!==undefined&&i===1;
            assert.equal(code.code,index);
            assert.equal(code.unicodeMapped,!(i===1&&variant==='missing'));
            assert.equal(!!code.missingGlyph,missing);
            assert.equal(g.byteStart,i);
            assert.equal(g.byteEnd,i+1);
            assert.ok(Math.abs(g.advance-advance)<1e-8);
            if(!missing&&code.glyphName!=='space'){
                assert.equal(code.outlineSource,'embedded-type1');
                assert.ok(g.outlineBounds?.length===4);
            }
            return {...code,advance:g.advance,origin:g.origin,bounds:g.outlineBounds};
        });
        return {glyphs,text,issues,title:entries(a,a.model.trailer.entries.Info).Title};
    });
    const hashes=[];
    for(const suffix of ['in','out']){
        const path=join(out,id+'-'+suffix+'.pdf');
        const page=await raster(path,strict(readFileSync(path)),1,1);
        hashes.push(sha(page));
        writeFileSync(path+'.png',page);
    }
    assert.equal(hashes[0],hashes[1]);
    save(id+'-rasters',hashes);
    console.log(id,text,hashes[0]);
}

after(() => verify('type1', out));
