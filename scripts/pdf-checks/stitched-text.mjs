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
import {test} from 'node:test';
import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {readFileSync, writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {verifier, sample, parse, read, engine, sha, out, save, setup} from './support/runtime.mjs';

const source='pdf-09-page-organization.pdf';
const stitch={operation:'stitchPages',pageNumbers:[1,2],direction:'horizontal'};
const {createPdf2DocumentSession:open}=await engine('editing/pdfDocumentSession');
const {pdfLocalFormTextProgram:allowed}=await engine('editing/pdfPageTextEditing');

test('PDF-K00-016 text state outlives ET but is restored on Q, clips and external state remain restricted',()=>{
    const obj=n=>({kind:'ref',objectNumber:n,generationNumber:0});
    const session=open(source,sample(source));
    try {
        session.apply(stitch);
        const a=session.ast();
        const item=read(a,{scope:'search',page:1,query:'Deck control'}).items[0].parts[0];
        const stream=a.model.resolve(obj(item.origin.streamReference[0]));
        const safe=program=>allowed(a.model.objects,stream,{nodes:program.split(' ').map(operator=>({
            supported:true,operator,operands:operator==='Tf'?[{kind:'name',value:'F2'},26]:[]}))});
        assert.ok(safe('BT Tf ET BT Tj ET'));
        assert.ok(safe('BT Tf ET q BT Tf Tj ET Q BT TJ ET'));
        for(const program of ['q BT Tf ET Q BT Tj ET','BT Tj ET','BT Tf ET W n BT Tj ET',
            'BT Tf ET gs BT Tj ET','q BT Tf Tj ET','Q BT Tf Tj ET','BT Tf re Tj ET'])
            assert.equal(safe(program),false,program);
    } finally {session.close();}
});

test('PDF-K00-016 resolve a search result to the second placed page and edit that occurrence through the active tree',
    ()=>setup(async({send,open,tool,query})=>{
    const {id,path}=await open(source);
    const status=()=>send('document.status',{id});
    const edit=async command=>tool('document_edit',{id,revision:(await status()).revision,edit:command});
    const history=direction=>send('document.command',{id,direction});
    const find=async(doc,term)=>{
        const {items}=await query(doc,'search',{page:1,query:term});
        assert.equal(items.length,1,term);
        return items[0].parts;
    };
    await send('document.pdfEdit',{id,revision:(await status()).revision,edit:stitch});
    const before=await status();
    const [part]=await find(id,'Deck control');
    const [left]=await find(id,'Foreword');
    assert.equal(part.origin.formPath.calls[0].formName,'Part2');
    assert.equal(left.origin.formPath.calls[0].formName,'Part1');
    assert.deepEqual(part.origin.formPath.calls,part.editTarget.formText.calls);
    assert.equal(part.editTarget.formText.leaf.nodeId,part.selection.nodeId);
    const change=target=>({operation:'replaceText',pageNumber:1,target,flow:'preserve-position',
        replacements:[{start:0,end:4,text:'Port'}]});
    const bad=structuredClone(part.editTarget);
    bad.formText.calls=left.editTarget.formText.calls;
    await assert.rejects(edit(change(bad)));
    assert.deepEqual(await status(),before);
    await edit(change(part.editTarget));
    await assert.rejects(edit(change(part.editTarget)));
    const check=async doc=>{
        const first=(await find(doc,'Foreword'))[0],second=await find(doc,'Port control');
        assert.deepEqual(first.rect,left.rect);
        assert.deepEqual(first.origin.streamReference,left.origin.streamReference);
        assert.ok(second.every(r=>r.origin.formPath.calls.length===1));
        assert.notDeepEqual(second[0].origin.streamReference,part.origin.streamReference);
        assert.equal((await query(doc,'search',{page:1,query:'Deck control'})).items.length,0);
        return {first,second};
    };
    const changed=await check(id);
    await history('undo');
    assert.equal((await find(id,'Deck control'))[0].text,'Deck control');
    await history('undo');
    assert.equal((await query(id,'search',{page:2,query:'Deck control'})).items[0].page,2);
    await history('redo');await history('redo');
    await check(id);
    const bytes=readFileSync(path);
    assert.deepEqual(bytes,sample(source));
    await send('document.save',{id});
    await send('document.discard',{id});
    const reopened=(await send('document.open',{path,editor:true})).id;
    await send('document.mode',{id:reopened,edit:true});
    const later=await check(reopened);
    const saved=readFileSync(path);
    assert.equal(parse(saved,{strictSyntax:true,strictPageTree:true}).pages.length,5);
    writeFileSync(join(out,'joined.pdf'),saved);
    const baseline=openBaseline(bytes);
    writeFileSync(join(out,'prior.pdf'),baseline);
    const proof=execFileSync(verifier,['-c',`
from pathlib import Path
from PIL import Image, ImageChops
import pikepdf, subprocess, sys, json, io
p=Path(sys.argv[1])
def load(name):
    path=p/(name+'.pdf')
    with pikepdf.open(path,attempt_recovery=False) as doc:
        assert len(doc.pages)==5
    data=subprocess.check_output(['pdftoppm','-f','1','-l','1','-singlefile','-r','144','-png',str(path)])
    (p/(name+'.png')).write_bytes(data)
    return Image.open(io.BytesIO(data)).convert('RGB')
before=load('prior')
after=load('joined')
area=ImageChops.difference(before,after).getbbox()
assert area and area[0]>=2*665 and area[2]<2*738,area
from pypdf import PdfReader
text=''.join(PdfReader(p/'joined.pdf',strict=True).pages[0].extract_text().split())
assert 'Portcontrol' in text and 'Deckcontrol' not in text and 'Foreword' in text,text
print(json.dumps({'rect':area,'pages':5,'leftUnchanged':True}))
`,out],{encoding:'utf8'});
    save('occurrence',{source,original:sha(bytes),saved:sha(saved),prior:sha(baseline),part,left,changed,later,
        undo:2,redo:2,wrongOccurrenceRejected:true,staleRejected:true,proof:JSON.parse(proof)});
}));
function openBaseline(bytes){
    const session=open(source,bytes);
    try {session.apply(stitch);return session.serialize();}
    finally {session.close();}
}
