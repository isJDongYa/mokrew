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
import {installed} from '../document-check.mjs';
import {testedFields} from './support/standard-field-cases.mjs';
import {witness} from './support/standard-sources.mjs';
import {verify} from './support/standard-verify.mjs';
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {out, engine, compile, save, sha} from './support/runtime.mjs';
import {exercise, candidate, store, strict} from './support/standard-session.mjs';

const {extractPdfViewerPreferences:authored,effectivePdfViewerSettings:effective}=await engine('document/pdfViewerPreferencesStructure');
const {effectivePdfVersion:version}=await installed('document/dist/pdf/document/pdfVersion.js');
const {loadProtectedPdfForReading:unlock}=await engine('document/pdfDocumentAccess');
const {createPdfDocumentAst:make}=await engine('document/pdfDocumentAst');
const {readPdfAstField:field}=await engine('document/pdfAstFields');
const operation='setViewerPreferences';
const cases=await testedFields('viewer');
const defaults={copies:1,duplex:'printer',pages:'all'};
const initial={copies:2,duplex:'DuplexFlipLongEdge',pages:[2,4,7,7]};
for(const [code,k,v,bad,expected] of [
    ['S17-387','duplex','Simplex',['Short',''],{duplex:'Simplex'}],
    ['S17-393','pageMode','FullScreen',['Unknown'],{exitFullScreenMode:'UseOutlines'}],
    ['S17-394','numCopies',3,[-1,0,1.5,2**53],{copies:3}],
    ['S17-398','printPageRange',[1,2,4,5],[[],[2,1],[1,0],[1,2,3],[.5,1],[1,2**53]],{pages:[1,2,4,5]}],
]){
    exercise(code,candidate(10),{operation,[k]:v},(a,changed)=>{
        const prefs=authored(a.model),settings=effective(a.model);
        assert.deepEqual(settings,changed?{...initial,...expected}:initial);
        assert.equal(prefs.nonFullScreenPageMode,'UseOutlines');
        assert.deepEqual(prefs[k],changed?v:({duplex:'DuplexFlipLongEdge',numCopies:2,printPageRange:initial.pages,pageMode:'UseThumbs'})[k]);
        return {prefs,settings};
    },s=>{
        for(const value of bad)assert.throws(()=>s.apply({operation,[k]:value}),/PDF/);
    });
}
exercise('legacy-printer',candidate(18),{operation,duplex:'DuplexFlipShortEdge',numCopies:3,printPageRange:[1,1]},(a,after)=>{
    const settings=effective(a.model);
    assert.equal(version(a.model),after?'1.7':'1.3');
    assert.deepEqual(settings,after?{duplex:'DuplexFlipShortEdge',copies:3,pages:[1,1]}:defaults);
    return {settings,version:version(a.model)};
});
exercise('legacy-fullscreen',candidate(47),{operation,pageMode:'FullScreen',nonFullScreenPageMode:'UseAttachments'},(a,after)=>{
    const prefs=authored(a.model),settings=effective(a.model);
    assert.equal(version(a.model),after?'2.0':'1.7');
    assert.equal(settings.exitFullScreenMode,after?'UseAttachments':undefined);
    return {prefs,settings,version:version(a.model)};
});

const base=witness('F190');
async function inspect(b){
    const ast=make(await unlock(b,'synthetic-v002-signed-mac-owner'),{repairPageTree:false});
    assert.equal(ast.model.security.decryption.status,'authenticated');
    const pref=authored(ast.model);
    assert.equal(pref.pageMode,'UseAttachments');
    assert.equal(pref.nonFullScreenPageMode,'UseAttachments');
    const settings=effective(ast.model);
    assert.equal(settings.exitFullScreenMode,undefined);
    const ref=ast.model.catalog.entries.ViewerPreferences;
    const owner=ref.kind==='ref'?ref:ast.model.trailer.entries.Root;
    const path=ref.kind==='ref'?['NonFullScreenPageMode']:['ViewerPreferences','NonFullScreenPageMode'];
    const result=field(ast,{owner,path,required:false,alternatives:[{type:'name',values:['UseAttachments']}]});
    assert.equal(result.value.value,'UseAttachments');
    assert.equal(result.version,2);
    assert.ok(result.source);
    assert.deepEqual(compile(ast),b);
    return {pref,settings,result,hash:sha(b)};
}
const proof=await inspect(base);
assert.deepEqual(await inspect(store('F190-untouched',base)),proof);
save('F190',proof);
for(const key of ['Duplex','NumCopies','PrintPageRange']){
    const row=cases.find(item=>item.key===key);
    const bytes=readFileSync(join(row.dir,'files',row.omission.sha256+'.pdf'));
    assert.equal(sha(bytes),row.omission.sha256);
    const a=strict(bytes),settings=effective(a.model);
    const label=({Duplex:'duplex',NumCopies:'copies',PrintPageRange:'pages'})[key];
    assert.deepEqual(settings,{...initial,[label]:defaults[label]});
    save(key+'-absent',{hash:sha(bytes),settings});
}
console.log('PASS 6 lifecycle tests, authenticated source and 3 omission controls');
verify('viewer',out);
