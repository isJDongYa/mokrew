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
import {readFileSync} from 'node:fs';
import {inflateSync} from 'node:zlib';
import {out, compile, engine, read, sample, sha, save} from './support/runtime.mjs';
import {apply, ref, dict, name, obj, entries, patch, strict, exercise} from './support/standard-session.mjs';
const {inspectSelectedPdfProfile:inspect}=await engine('document/pdfSelectedProfileInspection');
const {extractPdfLogicalStructure:structure}=await engine('document/pdfLogicalStructure');
import cases from './support/standard-archive.json' with { type: 'json' };
const input=index=>{
    const file=cases[index].file,bytes=sample(file);
    assert.equal(sha(bytes),cases[index].sha256);
    return {file,original:sha(bytes),bytes};
};
const scenario=(index,command)=>{
    const source=input(index),a=strict(source.bytes);
    return {...source,bytes:compile(apply(a,{objects:command(a)}))};
};
const namespaced=scenario(2704,a=>[
    patch(a,11,{RoleMapNS:dict({})}),
    patch(a,18,{S:name('T'),NS:ref(10)}),
]);
const split=scenario(2714,a=>{
    const data=inflateSync(a.model.resolve(ref(15)).data).toString('latin1');
    const cut=data.indexOf('/Link <</MCID 1');
    assert.ok(cut>0);
    const content=(id,text)=>obj(id,{kind:'stream',dict:dict({Length:text.length}),data:Buffer.from(text,'latin1')});
    const second=ref(33);
    const marked=page=>dict({Type:name('MCR'),Pg:ref(page),MCID:0});
    const firstPage=entries(a,6);
    return [
        patch(a,3,{Count:2,Kids:[ref(6),second]}),
        patch(a,4,{ParentTreeNextKey:5}),
        patch(a,6,{Annots:[ref(12)]}),
        patch(a,9,{Nums:[0,ref(21),1,ref(21),2,ref(22),3,[ref(21)],4,[ref(21),ref(22),ref(23),ref(24)]]}),
        obj(33,dict({...firstPage,Annots:[ref(13),ref(14)],Contents:ref(34),StructParents:4})),
        content(15,data.slice(0,cut)),content(34,data.slice(cut).replace(/MCID (\d+)/gu,(_,n)=>'MCID '+(Number(n)-1))),
        patch(a,21,{K:[ref(29),marked(6),ref(30),marked(33)]}),
        patch(a,29,{Pg:ref(6)}),patch(a,30,{Pg:second}),patch(a,31,{Pg:second}),
        patch(a,13,{P:second}),patch(a,14,{P:second}),
        patch(a,22,{K:[ref(31),1],Pg:second}),patch(a,23,{K:2,Pg:second}),patch(a,24,{K:3,Pg:second}),
        patch(a,26,{D:[second,name('Fit')]}),patch(a,27,{D:[second,name('Fit')]}),
    ];
});
const cmd={operation:'setMetadata',values:{Subject:'Two-page logical structure'}};
const title=a=>a.model.resolve(a.model.trailer.entries.Info)?.entries?.Subject;
for(const [key,source] of [['S06-019-custom',namespaced],['S06-020-split',split]]){
    exercise(key,source,cmd,a=>{
        const snapshot=structure(a.model);
        const tags=snapshot.elements.map(x=>({ref:x.ref,role:x.effectiveRole,kids:x.kids}));
        const text=read(a,{scope:'text',page:1}).items.map(item=>item.text);
        return {tags,text,subject:title(a)};
    });
    console.log(key,sha(source.bytes));
}

const profile=a=>inspect(a.model,'PDF/UA-2');
const rule=p=>p.checks.find(c=>c.code==='pdfua2-structure-types');
const comparisons=[];
for(const index of [...Array.from({length:14},(_,i)=>2694+i),2714,2715]){
    const source=input(index);
    const a=strict(source.bytes);
    const check=rule(await profile(a));
    assert.equal(check.passed,cases[index].url.includes('-pass-'),String(index));
    if(!check.passed){
        assert.ok(check.objects.length>0);
        assert.ok(check.diagnostics.every(issue=>check.objects.includes(issue.id)&&issue.ref));
        if(index===2703||index===2704){
            assert.equal(check.diagnostics[0].reason,'repeated-namespace');
            assert.ok(check.diagnostics[0].path.length>=2);
        }
        if([2699,2700,2701].includes(index))assert.equal(check.diagnostics[0].reason,'cycle');
    }
    comparisons.push({index,...cases[index],check});
}
save('S06-019-comparisons',comparisons);
for(const [key,source] of [['S06-019-custom',namespaced],['S06-020-split',split]]){
    const proof=[];
    for(const suffix of ['in','out']){
        const a=strict(readFileSync(out+'/'+key+'-'+suffix+'.pdf'));
        const logical=structure(a.model);
        const checks=(await profile(a)).checks;
        assert.deepEqual(checks.filter(x=>!x.passed),[]);
        const item={checks};
        if(source===namespaced){
            const node=logical.elements.find(x=>x.ref==='18:0');
            assert.equal(node.type,'T');
            assert.equal(node.namespace.ref,'10:0');
            assert.equal(node.effectiveRole.role,'P');
            assert.equal(node.effectiveRole.namespace.standard,'PDF2.0');
            assert.equal(node.effectiveRole.namespace.ref,'11:0');
            item.mapped=node;
        } else {
            const links=logical.elements.filter(node=>node.effectiveRole.role==='Link');
            assert.equal(links.length,2);
            assert.deepEqual(links[0].kids.map(x=>[x.pageRef,x.ref??x.mcid]),[['6:0','12:0'],['6:0',0],['33:0','13:0'],['33:0',0]]);
            item.pages=[];
            for(const page of [1,2]){
                const tag=page===1?'6:0':'33:0';
                const annotations=read(a,{scope:'annotations',page}).items.map(x=>x.annotation);
                const text=read(a,{scope:'text',page}).items;
                assert.deepEqual(annotations.map(x=>x.ref),page===1?['12:0']:['13:0','14:0']);
                const owner=key=>logical.parentTree.entries.find(entry=>entry.key===key).elementRefs;
                for(const x of annotations){
                    const obj=links.find(link=>link.kids.some(k=>k.pageRef===tag&&k.ref===x.ref));
                    assert.deepEqual(owner(x.structParent),[obj.ref]);
                    assert.equal(x.destination.pageNumber,2);
                }
                assert.deepEqual(text.map(i=>i.semanticTag.mcid),page===1?[0,0]:[0,1,2,3]);
                for(const span of text){
                    assert.equal('struct:'+owner(page===1?3:4)[span.semanticTag.mcid],span.structureElementId);
                    assert.equal(span.semanticTag.streamRef,page===1?'15:0':'34:0');
                }
                item.pages.push({text:text.map(t=>[t.text,t.structureElementId,t.semanticTag]),annotations});
            }
        }
        proof.push(item);
    }
    assert.deepEqual(proof[0],proof[1]);
    save(key+'-structure',proof);
}
console.log('S06-019/020 original suite, mapping and cross-page references verified');
