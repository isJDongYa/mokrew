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
import {test} from 'node:test';
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {out, engine, compile, read, save, sample, sha} from './support/runtime.mjs';
import {apply, open, ref, dict, name, obj, resolve, entries, patch, strict, store, snapshot, fileFor} from './support/standard-session.mjs';

const {inspectSelectedPdfProfile:inspect}=await engine('document/pdfSelectedProfileInspection');
const {extractPdfMetadata:meta}=await engine('document/pdfMetadataStructure');
const {readPdfFileAttachmentBytes:extract}=await engine('document/pdfAttachmentStructure');
import corpus from './support/standard-archive.json' with { type: 'json' };
const edit=(a,...objects)=>strict(compile(apply(a,{objects})));
const drop=(a,n,key)=>{
    const fields={...entries(a,n)};
    assert.notEqual(fields[key],undefined);
    delete fields[key];
    return obj(n,dict(fields));
};
function xmp(a,match,replace) {
    const id=a.model.catalog.entries.Metadata;
    const stream=resolve(a,id);
    const xml=stream.data.toString('utf8');
    assert.ok(xml.includes(match));
    const data=Buffer.from(xml.replace(match,replace));
    return obj(id,{kind:'stream',dict:dict({...stream.dict.entries,Length:data.length}),data});
}
const preflight=(a,label)=>inspect(a.model,label);
const rule=(report,code,expected)=>{
    const row=report.checks.find(c=>c.code===code);
    assert.ok(row,code);
    assert.equal(row.passed,expected,JSON.stringify(row));
    return row.objects;
};
function fixture(value) {
    const src=typeof value==='number'?corpus[value]:{file:value};
    const bytes=sample(src.file);
    if(src.sha256)assert.equal(src.sha256,sha(bytes));
    const parsed=strict(bytes);
    // Preserve the downloaded original as a separate control. Some corpus XRef
    // streams omit their own record. Start single-fault trials from a clean copy.
    const normalize=process.env.MOKREW_PDFA_FULL_BASE==='1' &&
        (value===836 || typeof value==='string' && value.startsWith('comparison-53-'));
    return {src:{...src,sha256:sha(bytes),normalize},a:normalize?strict(compile(parsed,{mode:'full'})):parsed};
}
async function observe(id,label,source,check) {
    const {a,src}=source;
    const bytes=store(id+'-in',compile(a));
    const session=open(src.file,bytes);
    const probe=async ast=>{
        const report=await preflight(ast,label);
        const detail=await check(ast,report);
        return {report,detail};
    };
    try {
        const before=await probe(session.ast());
        const original=session.ast().model.catalog.entries.Lang;
        const language=original==='fr-CA'?'fr-FR':'fr-CA';
        const command={operation:'setCatalogMetadata',language};
        const input=snapshot(session.ast(),bytes,before);
        assert.equal(session.apply(command).changed,true);
        assert.equal(session.ast().model.catalog.entries.Lang,language);
        const active=await probe(session.ast());
        assert.equal(session.undo(),true);
        assert.equal(session.ast().model.catalog.entries.Lang,original);
        assert.deepEqual(await probe(session.ast()),before);
        assert.equal(session.redo(),true);
        assert.deepEqual(await probe(session.ast()),active);
        const revision=session.ast().revision;
        const data=session.serialize();
        session.close();
        const out=store(id+'-out',data);
        const reopened=strict(out);
        assert.equal(reopened.model.catalog.entries.Lang,language);
        const after=await probe(reopened);
        assert.deepEqual(after,active);
        save(id,{src,label,command,revision,undo:true,redo:true,before:input,active,reopened:snapshot(reopened,out,after)});
    }finally{session.close();}
}

test('S06-001 a PDF/A claim never suppresses actual failed rules',async()=>{
    const first=fixture(fileFor(43));
    const neutral=edit(first.a,xmp(first.a,'a:part="4" a:conformance="F" a:rev="2020"',''));
    assert.ok(!meta(neutral.model).declarations.some(d=>d.family==='PDF/A'));
    const claimed=edit(neutral,xmp(neutral,'ua:part="2"','a:part="4" a:conformance="F" a:rev="2020" ua:part="2"'));
    for(const [kind,a,declared] of [['absent',neutral,false],['claim',claimed,true]]) {
        await observe('S06-001-'+kind,'PDF/A-4f',{...first,a},(ast,r)=>{
            rule(r,'pdfa-identification',declared);
            rule(r,'pdfa4f-embedded-file-tree',false);
            rule(r,'pdfa-embedded-fonts',false);
            assert.deepEqual(r.fonts.map(f=>[f.ref,f.pages]),[['5:0',[1,2]]]);
            return read(ast,{scope:'text',page:1}).items.map(v=>v.text);
        });
    }
});
test('S06-002 removal of a used CID font program reports the font reference and affected page',async()=>{
    const f=fixture(373);
    for(const good of [true,false]) {
        const a=good?f.a:edit(f.a,drop(f.a,21,'FontFile3'));
        await observe('S06-002-'+(good?'ok':'missing'),'PDF/A-1b',{...f,a},(t,r)=>{
            rule(r,'pdfa-embedded-fonts',good);
            assert.deepEqual(r.fonts.map(e=>[e.ref,e.embedded,e.pages]),[['12:0',good,[1]]]);
            assert.deepEqual(entries(t,12).DescendantFonts,[ref(15)]);
            assert.deepEqual(entries(t,15).FontDescriptor,ref(21));
            assert.deepEqual(entries(t,21).FontFile3,good?ref(24):undefined);
            return r.fonts;
        });
    }
});
test('S06-003 a marked catalog with no structure tree is not a level A document',async()=>{
    const f=fixture(239);
    for(const good of [true,false]) {
        const a=good?f.a:edit(f.a,drop(f.a,1,'StructTreeRoot'));
        await observe('S06-003-'+(good?'ok':'detached'),'PDF/A-1a',{...f,a},(t,r)=>{
            rule(r,'pdfa-marked',true);
            rule(r,'pdfa-structure-tree',good);
            return read(t,{scope:'text'}).items.map(i=>i.text).join('');
        });
    }
});
test('S06-004 Compatible paints normally but reduced stroke opacity is forbidden in A-1',async()=>{
    const f=fixture(388);
    for(const good of [true,false]) {
        const a=good?f.a:edit(f.a,patch(f.a,20,{CA:.45}));
        await observe('S06-004-'+(good?'ok':'alpha'),'PDF/A-1b',{...f,a},async(t,r)=>{
            rule(r,'pdfa1-transparency',good);
            assert.deepEqual(r.transparencyPages[0].reasons,good?[]:['stroke-alpha']);
            const other=await preflight(t,'PDF/A-2b');
            rule(other,'pdfa-transparency-blending-space',true);
            rule(other,'pdfa-identification',false);
            return other;
        });
    }
});
test('S06-005 transparent images use explicit group profiles or the document output intent',async()=>{
    const f=fixture(959);
    const group=edit(f.a,drop(f.a,1,'OutputIntents'));
    const page=entries(group,8);
    const managed=edit(group,patch(group,8,{Resources:dict({...page.Resources.entries,ColorSpace:dict({
        DefaultGray:[name('CalGray'),dict({WhitePoint:[.9505,1,1.089]})]
    })})}));
    const intent=edit(f.a,drop(f.a,8,'Group'));
    const neither=edit(group,drop(group,8,'Group'));
    const invalid=edit(group,patch(group,14,{CS:[name('ICCBased'),ref(15)]}));
    for(const [kind,a,pass] of [['ok',f.a,true],['managed',managed,true],['group',group,true],['intent',intent,true],['neither',neither,false],['invalid',invalid,false]]) {
        await observe('S06-005-'+kind,'PDF/A-2b',{...f,a},(t,r)=>{
            rule(r,'pdfa-transparency-blending-space',pass);
            if(kind==='invalid')rule(r,'pdfa-page-group-space',false);
            const errors=rule(r,'pdfa-image-device-space',['ok','managed','intent'].includes(kind));
            if(errors.length)assert.deepEqual(errors,['1 · 16:0 · DeviceGray']);
            assert.deepEqual(r.transparencyPages[0].reasons,['nonstroke-alpha']);
            return {group:entries(t,8).Group,intent:entries(t,1).OutputIntents};
        });
    }
});
test('S06-011 break a parent in a tagged A-3 tree',async()=>{
    const f=fixture(836);
    const base=edit(f.a,xmp(f.a,'pdfaid:part="2"','pdfaid:part="3"'));
    for(const good of [true,false]) {
        const a=good?base:edit(base,patch(base,22,{P:ref(10)}));
        await observe('S06-011-'+(good?'ok':'broken'),'PDF/A-3a',{...f,a},(t,r)=>{
            rule(r,'pdfa-identification',true);
            const ids=rule(r,'pdfa-structure-links',good);
            if(!good)assert.ok(ids.some(id=>id.includes('struct:22:0')&&id.includes('10:0')&&id.includes('16:0')));
            return ids;
        });
    }
});
test('S06-012 A-4 has a 2.x header and revision 2020 without a legacy conformance level',async()=>{
    const f=fixture('comparison-53-verapdf-a4-font-embedded.pdf');
    const bytes=Buffer.from(compile(f.a));
    bytes.write('%PDF-1.7',0,'ascii');
    const rev=edit(f.a,xmp(f.a,'pdfaid:rev="2020"','pdfaid:rev="2012"'));
    const legacy=edit(f.a,xmp(f.a,'pdfaid:rev="2020"','pdfaid:rev="2020" pdfaid:conformance="B"'));
    for(const [kind,a] of [['ok',f.a],['version',strict(bytes)],['revision',rev],['level',legacy]]) {
        await observe('S06-012-'+kind,'PDF/A-4',{...f,a},(t,r)=>{
            rule(r,'pdfa-identification',['ok','version'].includes(kind));
            rule(r,'pdfa4-version',kind!=='version');
            return meta(t.model).declarations;
        });
    }
});
test('S06-013 A-4f file payload, relationship and required tree are checked separately',async()=>{
    const f=fixture('comparison-53-verapdf-4f-embedded-pass.pdf');
    for(const [kind,a] of [['ok',f.a],['relationship',edit(f.a,drop(f.a,2,'AFRelationship'))],['tree',edit(f.a,drop(f.a,4,'EmbeddedFiles'))]]) {
        await observe('S06-013-'+kind,'PDF/A-4f',{...f,a},(t,r)=>{
            rule(r,'pdfa-identification',true);
            rule(r,'pdfa4f-embedded-file-tree',kind!=='tree');
            rule(r,'pdfa-file-relationship',kind!=='relationship');
            assert.equal(r.files.length,1);
            assert.equal(r.files[0].contentType,'application/octet-stream');
            const {bytes}=extract(t.model,ref(2));
            assert.ok(bytes.length>0);
            return {file:r.files[0],payload:sha(bytes)};
        });
    }
});
test('S06-014 A-4e model annotations require an authored fallback appearance',async()=>{
    for(const kind of ['pass','fail']) {
        const f=fixture('comparison-53-verapdf-4e-annotation-'+kind+'.pdf');
        await observe('S06-014-'+kind,'PDF/A-4e',f,(t,r)=>{
            rule(r,'pdfa-identification',true);
            const missing=rule(r,'pdfa4e-engineering-appearance',kind==='pass');
            if(kind==='fail')assert.deepEqual(missing,['annot:11:0']);
            return read(t,{scope:'annotations'}).items.map(v=>[v.annotation.subtype,v.annotation.id]);
        });
    }
});

const {decodePdfStream:decode}=await engine('content/pdfStreamContexts');
const invoice=Buffer.from('<Invoice id="D2026-114"><Currency>CNY</Currency><Total>158.52</Total></Invoice>\n');
const attach=(a,bytes,filename,mime)=>{
    const ef=ref(62),spec=ref(61);
    const checksum=createHash('md5').update(bytes).digest('latin1');
    return edit(a,patch(a,1,{AF:[spec],Names:dict({EmbeddedFiles:ref(60)})}),
        obj(60,dict({Names:[filename,spec]})),
        obj(61,dict({Type:name('Filespec'),F:filename,UF:filename,Desc:filename,
            EF:dict({F:ef,UF:ef}),AFRelationship:name('Data')})),
        obj(62,{kind:'stream',dict:dict({Type:name('EmbeddedFile'),Subtype:name(mime),Length:bytes.length,
            Params:dict({Size:bytes.length,CheckSum:checksum,ModDate:"D:20261218040000+08'00'"})}),data:bytes}));
};
function archiveSource(label) {
    const f=fixture(836);
    const [part,level]=label.slice(6).toUpperCase();
    const metadata=xmp(f.a,'pdfaid:part="2" pdfaid:conformance="A"','pdfaid:part="'+part+'" pdfaid:conformance="'+level+'"');
    return {...f,a:edit(f.a,metadata)};
}
function incomplete(a) {
    const stream=resolve(a,ref(20));
    const data=Buffer.from(decode(stream,a.model.objects).toString().replace('8 beginbfchar','7 beginbfchar').replace('<02> <006F>',''));
    return edit(a,obj(20,{kind:'stream',dict:dict({Length:data.length}),data}));
}
function payload(t,r) {
    const [attachment]=read(t,{scope:'attachments'}).items;
    assert.equal(attachment.filename,'invoice.xml');
    assert.equal(attachment.association,'Data');
    assert.equal(attachment.contentType,'application/xml');
    assert.deepEqual(attachment.associations.map(e=>e.scope),['document']);
    const file=extract(t.model,ref(61));
    assert.equal(sha(file.bytes),sha(invoice));
    return {file:r.files[0],digest:sha(file.bytes)};
}
for(const [id,label] of [['006','PDF/A-2u'],['010','PDF/A-3u']]) {
    test('S06-'+id+' '+label+' identifies the missing ToUnicode glyph while preserving other text and payloads',async()=>{
        const f=archiveSource(label);
        const a=id==='010'?attach(f.a,invoice,'invoice.xml','application/xml'):f.a;
        for(const good of [true,false]) {
            await observe('S06-'+id+'-'+(good?'ok':'gap'),label,{...f,a:good?a:incomplete(a)},(t,r)=>{
                rule(r,'pdfa-identification',true);
                rule(r,'pdfa-text-mapping',good);
                assert.equal(r.mapping.inspected,8);
                assert.equal(r.mapping.unresolved,false);
                const text=read(t,{scope:'text'}).items;
                assert.equal(text.map(i=>i.text).join(''),good?'document':'dcument');
                assert.deepEqual(text.flatMap(i=>i.sourceCodes.filter(g=>!g.unicodeMapped).map(g=>g.hex)),good?[]:['02']);
                assert.deepEqual(r.mapping.unmapped.map(g=>[g.page,g.font,g.stream,g.operatorIndex,g.glyphIndex,g.code]),
                    good?[]:[[1,'15:0','14:0',text[0].contentSource.operatorIndex,1,'02']]);
                return {text:text.map(i=>i.text),...(id==='010'?payload(t,r):{})};
            });
        }
    });
}
test('S06-007 multilingual structure and authored spans survive an archival round trip',async()=>{
    const f=fixture(2494),rgb=fixture(836);
    const marker='<pdfuaid:part>';
    const insert='<pdfaid:part xmlns:pdfaid="http://www.aiim.org/pdfa/ns/id/">2</pdfaid:part>'+
        '<pdfaid:conformance xmlns:pdfaid="http://www.aiim.org/pdfa/ns/id/">A</pdfaid:conformance>';
    const a=edit(f.a,xmp(f.a,marker,insert+marker),obj(150,resolve(rgb.a,ref(8))),
        obj(151,dict({...entries(rgb.a,4),DestOutputProfile:ref(150)})),patch(f.a,1,{OutputIntents:[ref(151)]}));
    const {extractPdfLogicalStructure:structure}=await engine('document/pdfLogicalStructure');
    await observe('S06-007-ok','PDF/A-2a',{...f,a},(t,r)=>{
        for (const rule of r.checks) assert.equal(rule.passed,true,rule.code);
        const data=structure(t.model),language=meta(t.model).language;
        assert.ok(['en-US','fr-CA'].includes(language));
        for(const node of data.elements)assert.equal(node.effectiveLanguage,language);
        const roles=type=>data.elements.filter(n=>n.effectiveRole.role===type);
        const rows=roles('TR'),heads=roles('TH'),cells=roles('TD');
        assert.equal(roles('Table').length,1);
        assert.deepEqual(rows.map(row=>row.kids.length),[2,3,4,3,4]);
        assert.equal(cells.length,10);
        const layout=node=>node.attributes.find(p=>p.owner==='Table')?.values;
        assert.deepEqual(heads.map(node=>layout(node).Scope),['Column','Column','Column','Column','Row','Row']);
        assert.deepEqual([layout(heads[0]).ColSpan,layout(heads[4]).RowSpan,layout(cells[0]).RowSpan],[3,2,2]);
        return {language,heads,cells,rows,profile:rgb.src};
    });
});

test('S06-008 plain text attached to an A-2 copy is prohibited but A-3 permits a related file',async()=>{
    const f=archiveSource('PDF/A-2b');
    for(const [part,present] of [[2,false],[2,true],[3,true]]) {
        const label='PDF/A-'+part+'b';
        const source=part===2?f:archiveSource(label);
        const a=present?attach(source.a,Buffer.from('Date and amount'),'record.txt','text/plain'):source.a;
        await observe('S06-008-'+(part===3?'related':present?'plain':'ok'),label,{...source,a},(t,r)=>{
            rule(r,'pdfa-identification',true);
            if(part===2)rule(r,'pdfa-embedded-file-type',!present);
            else rule(r,'pdfa-file-relationship',true);
            assert.equal(r.files.length,Number(present));
            return present?sha(extract(t.model,ref(61)).bytes):null;
        });
    }
});
test('S06-009 a structured invoice preserves the attachment bytes and media type',async()=>{
    const f=archiveSource('PDF/A-3b');
    const base=attach(f.a,invoice,'invoice.xml','application/xml');
    for(const good of [true,false]) {
        const a=good?base:edit(base,drop(base,61,'AFRelationship'));
        await observe('S06-009-'+(good?'ok':'missing'),'PDF/A-3b',{...f,a},(t,r)=>{
            rule(r,'pdfa-file-relationship',good);
            assert.equal(r.files.length,1);
            if(good)return payload(t,r);
            assert.equal(r.files[0].relationship,undefined);
            assert.equal(sha(extract(t.model,ref(61)).bytes),sha(invoice));
            return r.files[0];
        });
    }
});

after(() => verify('archive-objects', out));
if (process.env.MOKREW_VERAPDF_JAR) after(() => verify('archive-independent', out));
