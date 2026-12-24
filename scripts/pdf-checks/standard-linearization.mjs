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
import {witness} from './support/standard-sources.mjs';
import './support/standard-revisions.mjs';
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {join} from 'node:path';
import {out, parse, compile, save, sha, engine, read as readAgent} from './support/runtime.mjs';
import {apply, dict, store, open, candidate, ref} from './support/standard-session.mjs';

const historical=id=>witness(id);
const mode={strictPageTree:true,strictSyntax:true,repairPageTree:false};
const strict=bytes=>parse(bytes,{...mode,strictLinearization:true});
const original=store('F123-current',historical('F123'));
const initial=store('F123-revision',original.subarray(0,32133));
const example=store('F206',historical('F206'));
const full=store('first-page',candidate(38).bytes);

function read(a) {
    const report=a.source.linearization;
    const owner=report.parameterRef.replace(':',' ');
    const fields=a.objectNodes.get(owner).value.entries;
    assert.equal(report.status,'valid');
    assert.equal(report.pageCount,a.pages.length);
    assert.equal(report.firstPage.objectRef,fields.O+':0');
    assert.equal(report.expectedLength,fields.L);
    assert.equal(report.firstPage.index,fields.P??0);
    assert.equal(a.pages[fields.P??0].ref?.objectNumber??a.model.getPages()[fields.P??0].pageRef.objectNumber,fields.O);
    assert.equal(fields.E,report.firstPage.startOffset+report.hints.pageHints.pages[0].byteLength);
    assert.deepEqual(report.hints.streams.flatMap(s=>[s.offset,s.length]),fields.H);
    assert.equal(report.mainXrefOffset,fields.T);
    return {version:a.source.effectiveVersion,fields,report,source:a.objectNodes.get(owner).source};
}

test('distinguish the first revision boundary and stale hints in the current source',()=>{
    const current=parse(original,mode);
    assert.ok(current.source.linearization.status==='stale');
    assert.equal(current.source.linearization.issues[0].field,'L');
    assert.throws(()=>strict(original),{code:'pdf-linearization.invalid'});
    assert.deepEqual(compile(current),original);
    save('history',{current:{hash:sha(original),detail:current.source.linearization},first:read(strict(initial)),
        ordinary:read(strict(full)),nonzero:read(strict(example))});
});

// Compact the parameter dictionary in the original slot. Every byte of the
// file beyond that slot stays fixed so changed offsets cannot mask the cause.
const base=strict(example);
const parameter=read(base);
function variant(key,raw) {
    const entries=Object.entries(parameter.fields).map(([field,value])=>{
        const operand=key===field ? raw : Array.isArray(value)?'['+value.join(' ')+']':String(value);
        return operand==null?'':'/'+field+' '+operand;
    });
    const {startOffset,endOffset}=parameter.report.parameterSpan;
    const changed='<<'+entries.join('')+'>>';
    assert.ok(changed.length<=endOffset-startOffset);
    const data=Buffer.from(example);
    data.write(changed.padEnd(endOffset-startOffset,' '),startOffset,'ascii');
    return data;
}
const bad={Linearized:'2',L:'1410',H:'[556 117 20]',O:'1',E:'907',N:'3',T:'1211',P:'2'};
for(const [key,value] of Object.entries(parameter.fields)) test('linearization /'+key,()=>{
    const record={};
    for (const [label,raw] of Object.entries({missing:null,wrongType:'false',indirect:'1 0 R',invalid:bad[key]})) {
        const input=store(key+'-'+label,variant(key,raw));
        const recovered=parse(input,mode);
        assert.deepEqual(recovered.source.crossReferenceRepairs,[]);
        assert.deepEqual(recovered.pageTreeRepairs,[]);
        const issue=recovered.source.linearization?.issues[0];
        assert.equal(issue?.field,label==='missing' && key==='P'?'O':key,JSON.stringify(issue));
        assert.ok(issue.span.startOffset<issue.span.endOffset);
        assert.ok(recovered.pages.length===2);
        assert.throws(()=>strict(input),e=>e.code==='pdf-linearization.invalid' && e.detail.field===issue.field);
        record[label]={hash:sha(input),raw,issue};
    }
    const object=ref(Number(parameter.report.parameterRef.split(':')[0]));
    const forged=dict({...parameter.fields,[key]:0});
    assert.throws(()=>apply(base,{objects:[{ref:object,value:forged}]}),{code:'pdf-linearization.managed'});
    assert.deepEqual(read(base),parameter);
    save('entry-'+key,{key,value,record,parameter,managed:true});
});

test('fractional linearization versions remain readable and omission selects page zero',()=>{
    const old=Buffer.from(example);
    old.write('1.1',5,'ascii');
    const legacy=store('legacy-version',old);
    assert.equal(parse(legacy,mode).source.linearization.status,'unavailable');
    assert.throws(()=>strict(legacy),{code:'pdf-linearization.invalid'});
    const compatible=store('compatible',variant('Linearized','1.1'));
    assert.equal(read(strict(compatible)).report.version,1.1);
    assert.equal(read(strict(full)).report.firstPage.index,0);
    assert.equal(read(strict(full)).fields.P,undefined);
});

for (const [slug,source] of [['F206',example],['first-page',full]]) test(slug+' retired hints and preserved page identity',()=>{
    const a=strict(source),parameter=read(a);
    assert.deepEqual(compile(a),source);
    const session=open(slug+'.pdf',source);
    const title='Linearization proof '+slug;
    const old=session.ast().model.resolve(session.ast().model.trailer.entries.Info)?.entries.Title;
    try {
        const field=()=>session.ast().model.resolve(session.ast().model.trailer.entries.Info)?.entries.Title;
        assert.equal(session.apply({operation:'setMetadata',values:{Title:title}}).changed,true);
        assert.equal(field(),title);
        assert.equal(session.undo(),true);
        assert.equal(field(),old);
        assert.equal(session.redo(),true);
        assert.equal(field(),title);
        const complete=store(slug+'-full',compile(session.ast(),{mode:'full'}));
        const incremental=store(slug+'-edit',session.serialize());
        session.close();
        assert.deepEqual(incremental.subarray(0,source.length),source);
        const outputs=[incremental,complete].map(bytes=>{
            const reopened=strict(bytes);
            assert.equal(reopened.source.linearization,undefined);
            assert.equal(reopened.model.resolve(reopened.model.trailer.entries.Info).entries.Title,title);
            assert.deepEqual(reopened.source.crossReferenceRepairs,[]);
            assert.equal(reopened.pages.length,a.pages.length);
            return {sha256:sha(bytes),title,pages:reopened.pages.length};
        });
        const updated=strict(incremental);
        for(const [id,entry] of a.model.objectSources) {
            if(id!==parameter.report.parameterRef.replace(':',' ') && !parameter.report.hints.streams.some(s=>s.offset===entry.offset)) continue;
            assert.equal(updated.model.xref.entries.get(entry.objectNumber+' '+(entry.generationNumber+1))?.kind,'free');
            assert.ok(!updated.objectNodes.has(id));
        }
        save(slug+'-result',{hash:sha(source),parameter,title,undo:true,redo:true,outputs});
    } catch(e) {session.close();throw e;}
});

const {planPdfLinearizedFirstWindow:plan}=await engine('document/pdfLinearizedWindow');
test('S02-015 first window resolves all page objects without a tail read',()=>{
    const trace=[];
    const fetch=(start,end)=>{
        assert.ok(start>=0 && start<end && end<=1592);
        trace.push({start,end});
        return Buffer.from(full.subarray(start,end));
    };
    let data=fetch(0,512);
    const read=()=>plan(data,full.length);
    for(const end of [1024,1592]) {
        const need=read();
        assert.deepEqual(need,{kind:'range',start:data.length,end});
        data=Buffer.concat([data,fetch(need.start,need.end)]);
    }
    const input=read();
    assert.equal(input.kind,'first-page');
    assert.deepEqual([input.length,input.firstPageObject,input.end,input.pageCount,input.mainXrefOffset],[3127,16,1592,3,2748]);
    assert.deepEqual(input.hintRange,{offset:686,length:139});
    assert.deepEqual(input.dependencies.map(d=>d.objectRef).sort(),Array.from({length:8},(_,i)=>(16+i)+':0'));
    for (const dep of input.dependencies) {
        assert.ok(dep.end<=1592 && dep.start<dep.end);
        const token=data.toString('latin1',dep.start,dep.end);
        assert.ok(token.startsWith(dep.objectRef.replace(':',' ')+' obj'));
        assert.ok(token.endsWith('endobj'));
    }
    assert.equal(plan(data,full.length+1).kind,'full-file');
    const damaged=Buffer.from(data);
    damaged.write('0000002000',damaged.indexOf('0000001527'),'ascii');
    assert.equal(plan(damaged,full.length).kind,'full-file');
    store('first-window',data);
    save('S02-015',{trace,hash:sha(data),input});
});

test('S02-017 an invalid shared-object offset invalidates only the hint fast path',()=>{
    const bytes=Buffer.from(full);
    const at=bytes.indexOf('/S 49',686);
    assert.ok(at>=686 && at<825);
    bytes.write('/S 99',at,'ascii');
    const bad=store('shared-offset',bytes);
    const fast=plan(Buffer.from(bad.subarray(0,1592)),bad.length);
    assert.equal(fast.kind,'full-file');
    const damaged=parse(bad,mode);
    const status=damaged.source.linearization;
    assert.equal(status.status,'invalid');
    assert.equal(status.issues[0].field,'H');
    assert.match(status.issues[0].message,/\/S|shared/iu);
    assert.equal(status.issues[0].span.startOffset,686);
    assert.throws(()=>strict(bad),{code:'pdf-linearization.invalid'});
    const pageTexts=tree=>tree.pages.map((_,i)=>readAgent(tree,{scope:'text',page:i+1}).items[0].text);
    const titles=pageTexts(damaged);
    assert.deepEqual(titles,['FIELD CALIBRATION','CONTROL CHECK','FINAL HANDOFF']);
    assert.deepEqual(titles,pageTexts(strict(full)));
    assert.deepEqual(compile(damaged),bad);
    save('S02-017',{at,hash:sha(bad),fast,status,titles});
});

after(() => verify('linearization', out));
after(() => verify('revisions', out, out));
