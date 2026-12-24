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
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {fixtures, out, sha, save, sample, compile, engine} from './support/runtime.mjs';
import {strict, open, store} from './support/standard-session.mjs';
const {readPdfAgentSignatures}=await engine('document/pdfAgentAst');
const {inspectPdfSignatures}=await engine('document/pdfSignatureInspection');

const folder = join(out, 'controls');
verify('pades-samples', fixtures, folder);
const get=file=>readFileSync(join(folder,file));
const inputs=JSON.parse(get('cases.json'));
assert.equal(sha(sample(inputs.source)),inputs.sourceHash);
const trustAnchors=[String(get('test-root.pem'))];
const evidenceNow=new Date(inputs.observed);
const inspect=async a=>{
    const report=await inspectPdfSignatures(a.model,{trustAnchors,evidenceNow});
    return report.entries.filter(x=>x.integrity!=='unsigned');
};
for (const [label,input] of Object.entries(inputs.cases)){
    const prefix=label.startsWith('bb')?'015':label.startsWith('bt')?'016':label.startsWith('lt')?'017':'018';
    const id='S05-'+prefix+'-'+label;
    const bytes=get(label+'.pdf');
    assert.equal(sha(bytes),input.sha256);
    const a=strict(bytes);
    assert.throws(()=>open(label+'.pdf',bytes),{code:'PDF_SIGNED_EDITING_BLOCKED'});
    assert.throws(()=>compile(a,{mode:'full'}),{code:'signature'});
    const rows=await inspect(a),[row]=rows;
    const output=store(id,compile(a));
    assert.deepEqual(output,bytes);
    const reopened=strict(output);
    assert.deepEqual(await inspect(reopened),rows);
    const agent=await readPdfAgentSignatures(reopened,{scope:'signatures'},{});
    assert.equal(agent.network,'offline');
    assert.equal(agent.source.sha256,input.sha256);
    const read=agent.items.find(x=>x.scheme==='cades');
    assert.equal(row.integrity,read.integrity);
    assert.deepEqual(row.pades.signedFields,read.pades.signedFields);
    assert.equal(row.rangeStatus,'covered');
    assert.equal(row.subFilter,'ETSI.CAdES.detached');
    const negative={
        'bb-no-binding':'signing-certificate-missing',
        'bb-certificate':'signing-certificate-invalid',
        'bb-serial':'signing-certificate-invalid',
        'bb-attribute-time':'cms-signing-time',
    }[label];
    const invalid=negative?.startsWith('signing-certificate');
    assert.deepEqual(row.pades.signedFields.issues,negative?[negative]:[]);
    assert.ok(row.pades.signedFields.claimedTime);
    assert.equal(row.integrity,invalid?'invalid':'valid');
    if (!invalid) assert.equal(row.trust,'trusted');
    if(prefix==='015'){
        assert.equal(row.timestamp,undefined);
        assert.equal(row.pades.proofTime,undefined);
    } else if(label==='bt-unrelated'){
        assert.equal(row.timestamp.status,'invalid');
        assert.equal(row.pades.proofTime,undefined);
    } else {
        assert.equal(row.timestamp.status,'trusted');
        assert.equal(row.pades.proofTime.source,'signature');
        assert.equal(row.pades.proofTime.date,row.timestamp.date);
    }
    if (prefix==='017'||prefix==='018'){
        const expected=['lt-no-author-crl','archive-incomplete'].includes(label)?['Author']:
            label==='lt-no-issuer-crl'?['Issuer','Clock']:[];
        assert.deepEqual(row.pades.material.issues.map(x=>[x.subject,x.status]),expected.map(key=>['CN=Sandbox '+key,'missing']));
        assert.equal(row.validationEvidence.status,expected.length?'insufficient':'applicable');
        assert.equal(row.validationEvidence.timeSource,'signature');
    }
    if (prefix==='018'){
        const stamps=rows.filter(x=>x.kind==='timestamp');
        assert.equal(stamps.length,label==='archive-2'?2:1);
        assert.equal(row.pades.archives.length,stamps.length);
        const previous=[row.byteRange[2]+row.byteRange[3]];
        for (const [i,archive] of row.pades.archives.entries()){
            const stamp=stamps[i];
            assert.equal(stamp.integrity,'valid');
            assert.equal(stamp.timestamp.status,'trusted');
            assert.equal(archive.time,stamp.timestamp.date);
            assert.equal(archive.revision,stamp.revision);
            assert.equal(archive.end,stamp.byteRange[2]+stamp.byteRange[3]);
            assert.deepEqual(archive.previousEnds,previous);
            assert.ok(previous.every(offset=>offset<=archive.coversThrough));
            assert.deepEqual(archive.excluded,stamp.byteRange.slice(1,3));
            const incomplete=['archive-incomplete','archive-late-material'].includes(label);
            assert.equal(archive.material.length,incomplete?6:7);
            assert.deepEqual(archive.issues.map(x=>x.subject),incomplete?['CN=Sandbox Author']:[]);
            previous.push(archive.end);
        }
    }
    save(id,{label,input,rows,agent,observed:inputs.observed});
    console.log(label,row.integrity,row.pades.signedFields.issues,row.pades.material?.issues.map(x=>x.status));
}

after(() => verify('pades', folder, out));
