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
import {witness} from './standard-sources.mjs';
import assert from 'node:assert/strict';
import * as crypto from 'node:crypto';
import {engine, parse, save, sample, sha, compile} from './runtime.mjs';
import {open, store, apply} from './standard-session.mjs';

const {createPdfDocumentAst:make}=await engine('document/pdfDocumentAst');
const {loadCertificateProtectedPdf:certificate,loadProtectedPdfForReading:unlock}=await engine('document/pdfDocumentAccess');
const {createPdfProtectedIncrementalUpdate:protect}=await engine('document/pdfProtectedIncrementalUpdate');
const {readPdfAstField:read}=await engine('document/pdfAstFields');
const {openPdf2CertificateProtectedSession:openCertificate}=await engine('editing/pdfDocumentSession');
const environmentBonds={requireById:key=>key==='mokrew.trait.environment.cryptography'?crypto:undefined};
const identity={bundle:sample('certificate-85/alina.p12'),password:'synthetic-only-85'};
const credentials={F034:'synthetic-protected-edit-owner',F032:'synthetic-protected-edit-owner',F011:'synthetic-v001-v002-increment-owner'};
const passwords=id=>credentials[id];
const input=id=>witness(id);
const authenticate=async(id,b)=>{
    const m=id==='F132'?await certificate(b,identity):unlock(b,passwords(id));
    assert.equal(m.security.decryption.status,'authenticated');
    return make(m,{repairPageTree:false});
};
const detail=(a,rule)=>{
    const {value,source,diagnostic,version,origin,raw,type,indirect}=read(a,rule);
    if(diagnostic)return {diagnostic,version};
    return {source,version,origin,raw,type,indirect,
        value:rule.path.at(-1)==='Encrypt' && value ? value.entries.Filter : value};
};

async function history(id,command,inspect){
    const source=store(id,input(id));
    const initial=await authenticate(id,source);
    const before=inspect(initial,false);
    const session=id==='F132'?(await openCertificate(id+'.pdf',source,identity,{environmentBonds})).native
        :open(id+'.pdf',source,{environmentBonds,password:passwords(id)});
    let result;
    try {
        assert.equal(session.apply(command).changed,true);
        const after=inspect(session.ast(),true);
        assert.ok(session.undo());
        assert.deepEqual(inspect(session.ast(),false),before);
        assert.ok(session.redo());
        assert.deepEqual(inspect(session.ast(),true),after);
        result=store(id+'-out',session.serialize());
    } finally {session.close();}
    assert.ok(result.length>source.length);
    assert.deepEqual(result.subarray(0,source.length),source);
    const reopened=await authenticate(id,result);
    const actual=inspect(reopened,true);
    const meta={id,input:sha(source),output:sha(result),command,before,actual,undo:true,redo:true};
    save(id,meta);
    return {source,result,initial,reopened};
}

// Author and re-open physical, owner-authenticated controls separately from
// the production editor. No draft with a failed rule may enter its undo stack.
async function controls(id,source,initial,rule,mutate,variants){
    const proof=[];
    const protection=protect(parse(source).model,initial.model,passwords(id));
    assert.ok(protection);
    try{
        for(const [label,value,expected] of variants){
            const change=mutate(value);
            const mutation={objects:[change]};
            const retained=expected==='pdf-field.preservation-only';
            const invalid=expected?.startsWith('pdf-field.');
            if(invalid)assert.throws(()=>apply(initial,mutation,[rule]),err=>err.code===expected);
            const draft=apply(initial,mutation,invalid?undefined:[rule]);
            const tag=id+'-'+rule.path.at(-1)+'-'+label;
            const bytes=store(tag,compile(draft,{protection}));
            assert.ok(bytes.length>source.length);
            const ast=await authenticate(id,bytes);
            const entry=detail(ast,rule);
            assert.equal(entry.diagnostic?.code??entry.origin,retained?'local':expected,tag);
            const current=ast.model.resolve(change.ref).entries;
            assert.deepEqual(current,change.value.entries);
            proof.push({tag,hash:sha(bytes),entry,invalid,editorRejected:!!invalid,expected,owner:rule.owner.objectNumber,entries:change.value.entries});
        }
    }finally{protection.close();}
    return proof;
}

export {authenticate,history,detail,controls};
