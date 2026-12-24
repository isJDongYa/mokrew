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
import {installed} from '../../document-check.mjs';
import {resolvePdfFixture} from '../../pdf-edit-cycle.mjs';
import assert from 'node:assert/strict';
import {join} from 'node:path';
import {writeFileSync, readFileSync, readdirSync} from 'node:fs';
import {fixtures, sample, engine, save, out, parse, read, sha} from './runtime.mjs';
const {applyPdfDocumentAstMutation:apply}=await engine('document/pdfDocumentAst');
const {createPdf2DocumentSession:open}=await engine('editing/pdfDocumentSession');
const { pdfDict:dict, pdfName:name } = await installed('document/dist/pdf/syntax/pdfObjectValues.js');
const ref=(objectNumber,generationNumber=0)=>({kind:'ref',objectNumber,generationNumber});
const obj=(n,value)=>({ref:typeof n==='number'?ref(n):n,value});
const resolve=(a,v)=>v?.kind==='ref'?a.model.resolve(v):v;
const entries=(a,v)=>resolve(a,typeof v==='number'?ref(v):v).entries;
const patch=(a,n,fields)=>obj(n,dict({...entries(a,n),...fields}));
const strict=bytes=>parse(bytes,{strictPageTree:true,strictSyntax:true,repairPageTree:false});
const marks=a=>read(a,{scope:'outline'}).items;
const annotations=a=>read(a,{scope:'annotations'}).items.map(i=>i.annotation);
const files = readdirSync(fixtures);
const fileFor = id => resolvePdfFixture(files, id);
function store(id,bytes){
    const path=join(out,id+'.pdf');
    writeFileSync(path,bytes);
    const copy=readFileSync(path);
    assert.equal(sha(copy),sha(bytes));
    return copy;
}
function snapshot(a,bytes,detail) {
    return {hash:sha(bytes),version:a.model.header.version,revision:a.revision,
        spans:Object.fromEntries([...a.objectNodes].map(([k,n])=>[k,n.source?.objectSpan??n.source?.valueSpan])),
        diagnostics:a.diagnostics,detail};
}
function candidate(n,seed){
    const file=fileFor(n),original=sample(file);
    const bytes=seed?seed(original,file):original;
    return {file,original:sha(original),bytes};
}
function exercise(id,input,command,inspect,guard) {
    const {file,bytes,original}=input;
    const source=store(id+'-in',bytes);
    const before=inspect(strict(source),false);
    const s=open(file,source);
    try {
        const inputSnapshot=snapshot(s.ast(),source,inspect(s.ast(),false));
        assert.deepEqual(inputSnapshot.detail,before);
        if(guard)guard(s);
        const edit=s.apply(command);
        assert.equal(edit.changed,true);
        const after=inspect(s.ast(),true);
        assert.notDeepEqual(after,before);
        assert.equal(s.undo(),true);
        assert.deepEqual(inspect(s.ast(),false),before);
        assert.equal(s.redo(),true);
        assert.deepEqual(inspect(s.ast(),true),after);
        const revision=s.ast().revision;
        const bytes=s.serialize();
        s.close();
        const output=store(id+'-out',bytes);
        const reopened=strict(output);
        const actual=inspect(reopened,true);
        assert.deepEqual(actual,after);
        assert.notEqual(sha(output),sha(source));
        save(id,{file,original,command,before:inputSnapshot,revision,after,undo:true,redo:true,reopened:snapshot(reopened,output,actual)});
    } catch(error) {s.close();throw error;}
}
function prepare(bytes,file,commands) {
    const s=open(file,bytes);
    try {
        for(const cmd of commands) assert.equal(s.apply(cmd).changed,true);
        return s.serialize();
    } finally {s.close();}
}
export {apply,open,ref,dict,name,obj,resolve,entries,patch,strict,marks,annotations,fileFor,
    store,snapshot,candidate,exercise,prepare};
