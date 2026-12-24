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
import { out, parse, sample, save, setup, sha, verifier } from './support/runtime.mjs';
import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { execFileSync } from 'node:child_process';
import { join } from 'node:path';
const fixture='pdf-core-mokrew-k195-198-duplicated-private-20261214-8e32.pdf';
const layers='pdf-ui-118-hidden-visible-20261212-a9f3.pdf';
const dynamic='pdf-12-presentation-layers.pdf';
const witness=(path,scopes)=>JSON.parse(execFileSync(verifier,['-c',`
import pikepdf as pk,json,sys
pdf=pk.open(sys.argv[1],attempt_recovery=False)
assert not pdf.check_pdf_syntax(),pdf.check_pdf_syntax()
scopes=json.loads(sys.argv[2])
assert '/Prev' not in pdf.trailer
p=pdf.pages[0]
raw=open(sys.argv[1],'rb').read()
decoded=b''.join(o.read_bytes() for o in pdf.objects if isinstance(o,pk.Stream))
s=raw+decoded
if '118' in sys.argv[1].split('/')[-1]:
    assert b'VISIBLE-118' in decoded and b'HIDDEN-118' not in decoded and b'HIDDEN-KEEP-118' not in decoded
    assert len(pdf.Root.OCProperties.OCGs)==1
    print(json.dumps([str(x.Name) for x in pdf.Root.OCProperties.OCGs]))
else:
    assert str(pdf.docinfo.Author)=='PRESERVED-198'
    assert b'PUBLIC-195' in s
    texts=[str(a[0]) for a,op in pk.parse_content_stream(p) if str(op)=='Tj']
    assert texts.count('DUPLICATE-195')==(2 if 'hiddenLayers' in scopes else 3)
    assert ('KEEP-HIDDEN-195' in texts)==('hiddenLayers' not in scopes)
    assert len(pdf.Root.OCProperties.OCGs)==int('hiddenLayers' not in scopes)
    w=pdf.Root.AcroForm.Fields[0]
    assert str(w.T)=='Order number'
    for key in ['/V','/DV','/AP','/RV']:assert (key in w)==('formValues' not in scopes)
    link=next(a for a in p.Annots if a.Subtype==pk.Name.Link)
    assert str(link.A.URI)=='https://example.org/'
    assert ('/Next' in link.A)==('/OpenAction' in pdf.Root)==('/JavaScript' in pdf.Root.Names)==('javascript' not in scopes)
    assert len(p.Annots)==(2 if 'discussion' in scopes else 5)
    for scope,strings in {'formValues':['VALUE','APPEARANCE','DEFAULT','RICH'],'javascript':['SCRIPT','RUN','KEY'],
                              'discussion':['AUTHOR','NOTE','REPLY','POPUP']}.items():
        for word in strings:
            token=(word+'-198').encode()
            assert (token in s)==(scope not in scopes),(token,scopes)
    print(json.dumps(dict(texts=texts,annotations=len(p.Annots),formKeys=list(w.keys()))))
`,path,JSON.stringify(scopes)],{encoding:'utf8'}));
test('PDF-K-198 selective cleanup on four scopes, combined removal and fail-closed stateful layers',()=>setup(async({send,open})=>{
    const {id,path}=await open(fixture);
    const project=async(id,view,options={})=>(await send('document.preview',{id,view,...options})).content;
    const inspect=id=>project(id,'clean-copy-options');
    const initial=await inspect(id);
    const keys=Object.keys(initial.scopes);
    assert.deepEqual(initial.scopes,{hiddenLayers:1,discussion:3,javascript:3,formValues:1});
    const results=[];
    async function check(id,name,scopes){
        const {base64,coverage}=await project(id,'clean-copy',{scopes});
        assert.equal(coverage.verified,true);
        assert.deepEqual(coverage.handled,['history',...scopes]);
        for(const key of scopes)assert.equal(coverage.remaining[key],0);
        assert.ok(coverage.uncovered.includes('page-text-and-images'));
        if(name!=='118'){
            for(const key of keys)assert.equal(coverage.retained.includes(key),!scopes.includes(key));
        }
        const file=join(out,name+'.pdf');
        writeFileSync(file,Buffer.from(base64,'base64'),{flag:'wx'});
        const bytes=readFileSync(file);
        assert.equal(parse(bytes).model.xref.revisions.length,1);
        results.push({name,scopes,sha:sha(bytes),coverage,oracle:witness(file,scopes)});
    }
    await check(id,'keep',[]);
    for(const key of keys)await check(id,key,[key]);
    await check(id,'combined',keys);
    for(const scopes of [['hiddenLayers','hiddenLayers'],['not-a-category']])
        await assert.rejects(project(id,'clean-copy',{scopes}),/stale/);
    assert.deepEqual(await inspect(id),initial);
    assert.deepEqual(readFileSync(path),sample(fixture));
    const other=await open(layers);
    await check(other.id,'118',['hiddenLayers']);
    const unsafe=await open(dynamic);
    await assert.rejects(project(unsafe.id,'clean-copy',{scopes:['hiddenLayers']}),/隐藏图层/);
    assert.deepEqual(readFileSync(unsafe.path),sample(dynamic));
    save('scopes',{inputs:[fixture,layers,dynamic].map(name=>({name,sha:sha(sample(name))})),initial,results});
}));
