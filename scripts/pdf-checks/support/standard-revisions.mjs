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
import {test} from 'node:test';
import {compile, engine, save, sha} from './runtime.mjs';
import {apply, candidate, dict, obj, open, strict, store} from './standard-session.mjs';
const {planPdfCompilation}=await engine('document/pdfDocumentCompiler');

function ids(ast) {
    const pair=ast.model.resolve(ast.model.trailer.entries.ID);
    assert.equal(pair.length,2);
    return pair.map(v=>Buffer.from(ast.model.resolve(v),'latin1').toString('hex'));
}
function revision(lead,input,tag) {
    const title=lead+' '+tag;
    const before=strict(input),session=open(lead+'.pdf',input);
    assert.deepEqual(compile(before),input);
    const heading=a=>a.model.resolve(a.model.trailer.entries.Info)?.entries.Title;
    try {
        const checked=()=>assert.equal(heading(session.ast()),title);
        assert.equal(session.apply({operation:'setMetadata',values:{Title:title}}).changed,true);
        checked();
        assert.ok(session.undo());
        assert.equal(heading(session.ast()),heading(before));
        assert.ok(session.redo());
        checked();
        const full=store(lead+'-'+tag+'-full',compile(session.ast(),{mode:'full'}));
        const incremental=store(lead+'-'+tag+'-inc',session.serialize());
        session.close();
        const expected=ids(before);
        const results={};
        for(const [kind,data] of [['inc',incremental],['full',full]]) {
            const ast=strict(data);
            assert.deepEqual(compile(ast),data);
            assert.equal(heading(ast),title);
            const pair=ids(ast);
            assert.equal(pair[0],expected[0]);
            assert.notEqual(pair[1],expected[1]);
            assert.match(pair[1],/^[0-9a-f]{32}$/u);
            if (kind==='inc') {
                assert.deepEqual(data.subarray(0,input.length),input);
                assert.equal(ast.model.xref.revisions.length,before.model.xref.revisions.length+1);
                assert.equal(ast.model.trailer.entries.Prev,before.model.xref.revisions[0].startOffset);
            } else {
                assert.equal(ast.model.xref.revisions.length,1);
                assert.equal(ast.model.trailer.entries.Prev,undefined);
            }
            results[kind]={ids:pair,sha256:sha(data),xref:ast.model.xref.revisions[0].startOffset};
        }
        return {incremental,full,proof:{title,before:expected,hash:sha(input),undo:true,redo:true,...results}};
    } catch(e) {session.close();throw e;}
}
test('S02-011 permanent identifier and distinct successive revision identifiers',()=>{
    const original=store('tagged-base',candidate(8).bytes);
    const first=revision('tagged',original,'first');
    const second=revision('tagged',first.incremental,'next');
    assert.deepEqual(first.proof.inc.ids,second.proof.before);
    assert.equal(new Set([first.proof.before[1],first.proof.inc.ids[1],second.proof.inc.ids[1]]).size,3);
    save('S02-011',{version:strict(original).source.effectiveVersion,first:first.proof,second:second.proof});
});
function consumers(a,compressed) {
    const graph=a.model;
    const links=[graph.catalog.entries.HarborObjStreamWitness,graph.getPages()[0].dict.entries.Resources.entries.Font.entries.F1];
    const values=links.map(v=>graph.resolve(v));
    assert.equal(values[0],'Compressed second');
    assert.deepEqual([values[1].entries.Type.value,values[1].entries.BaseFont.value],['Font','Helvetica']);
    const locations=links.map(ref=>{
        const id=ref.objectNumber+' '+ref.generationNumber;
        const origin=a.objectNodes.get(id).source;
        const incoming=graph.objectReferences.incoming.get(id);
        assert.equal(origin.kind,compressed?'compressed':'in-use');
        if (compressed) assert.equal(origin.objectStreamNumber,25);
        assert.equal(incoming.length,1);
        return {id,path:incoming[0].path,owner:incoming[0].fromKey,origin};
    });
    assert.deepEqual(locations.map(x=>x.path),[['HarborObjStreamWitness'],['Resources','Font','F1']]);
    return {locations,values};
}
test('S02-012 full copy expands both compressed values after explicit repair of an unrelated dead link',()=>{
    const original=store('hybrid-source',candidate(37).bytes);
    const tree=strict(original);
    const before=consumers(tree,true);
    assert.deepEqual(tree.model.objectReferences.unresolved.map(e=>[e.path,e.toKey]),[[['RetiredWitness'],'22 0']]);
    const plan=planPdfCompilation(tree,'full');
    assert.ok(plan.blockers.some(b=>b.code==='unresolved-reference'));
    assert.throws(()=>compile(tree,{mode:'full'}),/22 0/u);
    const {RetiredWitness,...entries}=tree.model.catalog.entries;
    const fixed=apply(tree,{objects:[obj(tree.model.trailer.entries.Root,dict(entries))]});
    assert.equal(fixed.model.objectReferences.unresolved.length,0);
    const bytes=store('hybrid-base',compile(fixed));
    const corrected=strict(bytes);
    assert.deepEqual(consumers(corrected,true).values,before.values);
    assert.equal(corrected.model.catalog.entries.RetiredWitness,undefined);
    const edited=revision('hybrid',bytes,'expanded');
    const still=consumers(strict(edited.incremental),true);
    const written=strict(edited.full);
    const after=consumers(written,false);
    assert.deepEqual(still.values,before.values);
    assert.deepEqual(after.values,before.values);
    assert.deepEqual(written.model.objectReferences.unresolved,[]);
    assert.ok(![...written.objectNodes.values()].some(n=>n.value?.dict?.entries?.Type?.value==='ObjStm'));
    save('S02-012',{version:tree.source.effectiveVersion,before,still,after,excluded:{RetiredWitness},proof:edited.proof});
});
