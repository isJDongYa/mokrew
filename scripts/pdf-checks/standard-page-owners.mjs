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
import {installed} from '../document-check.mjs';
import {witness} from './support/standard-sources.mjs';
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {out, engine, parse, compile, save, sha} from './support/runtime.mjs';
import {dict, ref, obj, name, apply, store, open} from './support/standard-session.mjs';
const {createPdfIncrementalUpdate:fixture}=await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const {inspectPdfPageFields:issues}=await engine('document/pdfPageFields');
const {readPdfLegacyPresentationHidden:hidden}=await engine('document/pdfPresentationStructure');
const {extractPdfAnnotationTabOrders:tabs}=await engine('document/pdfAnnotationTabOrder');
const {extractPdfCatalogResources:resources}=await engine('document/pdfCatalogResources');
const source=stem=>witness(stem);
const settings={strictPageTree:true,strictSyntax:true,repairPageTree:false};
const strict=b=>parse(b,{...settings,strictPageFields:true});
const members=v=>(v.kind==='stream'?v.dict:v).entries;
const get=(a,n)=>members(a.model.resolve(ref(n)));
const page=(a,n=1)=>a.model.getPages()[n-1];
const data=n=>({kind:'stream',dict:dict({Type:name('Metadata'),Subtype:name('XML')}),data:Buffer.from(
    '<x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">'+
    '<rdf:Description rdf:about="" xmlns:pdfaid="http://www.aiim.org/pdfa/ns/id/" pdfaid:part="'+n+
    '" pdfaid:conformance="B"/></rdf:RDF></x:xmpmeta>')});
function patch(a,n,replacements) {
  const original=a.model.resolve(ref(n));
  const fields=dict(Object.fromEntries(Object.entries({...members(original),...replacements}).filter(([,v])=>v!==undefined)));
  return obj(n,original.kind==='stream'?{...original,dict:fields}:fields);
}
const related={};
const specs=[
    ['S11-067','F038',3,'AF'],['S13-382','F038',16,'AF'],['S11-068','F003',5,'Annots'],
    ['S11-070','F177',3,'B'],['S11-078','F178',7,'Hid'],['S11-085','F001',3,'Parent'],
    ['S11-086','F235',3,'PieceInfo'],['S11-091','F003',5,'StructParents'],['S11-092','F003',5,'Tabs'],
    ['S11-093','F189',3,'TemplateInstantiated'],['S11-111','F038',2,'MediaBox'],
    ['S11-112','F145',2,'Resources'],['S11-113','F098',2,'Rotate'],['S13-344','F128',16,'PieceInfo'],
    ['S13-371','F127',6,'PieceInfo'],['S13-404','F098',7,'PieceInfo'],
];
for(const file of new Set(specs.map(t=>t[1]))) test(file+' cold storage and history',()=>{
    const original=store(file,source(file));
    let bytes=original;
    if (file==='F145') {
        const prior=parse(bytes,settings);
        assert.deepEqual(issues(prior.model),[{owner:'4:0',field:'Annots',code:'pdf-page.owner'}]);
        assert.throws(()=>strict(bytes),{code:'pdf-page.owner'});
        assert.deepEqual(get(prior,26).P,ref(3));
        // Raw evidence is retained. Correct just the inconsistent annotation
        // back-reference on the exercise copy, leaving both pages intact.
        bytes=store(file+'-corrected',compile(apply(prior,{objects:[patch(prior,26,{P:ref(4)})]})));
    }
    const a=strict(bytes);
    assert.deepEqual(compile(a),bytes);
    const s=open(file+'.pdf',bytes);
    const read=tree=>specs.filter(t=>t[1]===file).map(([,f,n,k])=>get(tree,n)[k]);
    const before=read(a);
    assert.ok(before.every(x=>x!=null),file+' missing owner');
    const title='Page scopes '+file;
    try {
        assert.ok(s.apply({operation:'setMetadata',values:{Title:title}}).changed);
        assert.deepEqual(read(s.ast()),before);
        assert.ok(s.undo());assert.deepEqual(read(s.ast()),before);
        assert.ok(s.redo());assert.deepEqual(read(s.ast()),before);
        const edited=store(file+'-out',s.serialize());s.close();
        const after=strict(edited);
        assert.deepEqual(read(after),before);
        assert.equal(after.model.resolve(after.model.trailer.entries.Info).entries.Title,title);
        assert.deepEqual(edited.subarray(0,bytes.length),bytes);
        related[file]={a,after};
        save(file,{original:sha(original),input:sha(bytes),version:a.source.effectiveVersion,output:sha(edited),
            pages:a.model.getPages().length,before,history:true});
    } catch(error) {s.close();throw error;}
});

for (const [code,file,n,key] of specs) test(code+' '+file+' '+n+' '+key,()=>{
    const {a,after}=related[file];
    const fields=get(a,n),declared=fields[key];
    assert.deepEqual(get(after,n)[key],declared);
    const cases=[];
    function check(label,changes,problem,others=[],version) {
        const replacements=[patch(a,n,changes),...others];
        const raw=fixture(a.model,{objects:replacements});
        if(version) raw.write(version,5,'ascii');
        const bytes=store(code+'-'+label,raw);
        const result={label,hash:sha(bytes),problem};
        cases.push(result);
        if (problem) {
            assert.throws(()=>strict(bytes),error=>{
                result.failure=error.detail??error.message;result.code=error.code;
                return error.code===problem;
            },label);
            if (!version) assert.throws(()=>apply(a,{objects:replacements}),error=>
                error.code===problem || problem==='pdf-pages.invalid-field'&&/Parent|Kids/u.test(error.message),label);
        } else {
            const tree=strict(bytes);
            assert.deepEqual(compile(tree),bytes);
            result.version=tree.source.effectiveVersion;
            return tree;
        }
    }
    const omit=()=>check('omit',{[key]:undefined});
    const bad=type=>check('type',{[key]:type??false},'pdf-page.type');
    let evidence={};
    switch (key) {
        case 'AF': {
            bad();omit();
            check('not-file',{AF:[ref(2)]},'pdf-page.file');
            const catalog=meta=>patch(a,1,{Version:undefined,Metadata:meta?ref(99):undefined});
            check('off',{},'pdf-page.version',[catalog(false)],'1.7');
            check('earlier',{},'pdf-page.version',[catalog(true),obj(99,data(2))],'1.7');
            const enabled=check('claim',{},undefined,[catalog(true),obj(99,data(3))],'1.7');
            assert.deepEqual(get(enabled,n).AF,declared);
            evidence.relations=declared.map(r=>[r.objectNumber,get(a,r.objectNumber).AFRelationship.value]);
            assert.deepEqual(evidence.relations.map(x=>x[0]),n===3?[8,12]:[8,19]);
            break;
        }
        case 'Annots':
            bad();
            check('foreign',{Annots:[get(a,6).Annots[0]]},'pdf-page.owner');
            assert.equal(get(omit(),5).Annots,undefined);
            evidence.owners=declared.map(r=>a.model.resolve(r).entries.P?.objectNumber);
            break;
        case 'B':
            bad();omit();
            check('foreign',{B:[ref(4)]},'pdf-page.owner');
            assert.deepEqual(declared.map(r=>a.model.resolve(r).entries.P),[ref(3),ref(3)]);
            break;
        case 'Hid': {
            const states=tree=>tree.model.getPages().map(p=>hidden(tree.model,p.dict,p.inheritance.ancestors,tree.source.effectiveVersion));
            evidence.flags=states(after);
            assert.deepEqual(evidence.flags,[undefined,true,false,true]);
            const inherited=omit();
            assert.deepEqual(states(inherited),[undefined,true,true,true]);
            const defaults=check('default',{Hid:undefined},undefined,[patch(a,5,{Hid:undefined})]);
            assert.deepEqual(states(defaults).map(v=>v??false),[false,false,false,true]);
            assert.ok(states(check('retired',{},undefined,[],'1.3')).every(v=>v===undefined));
            bad(4);
            check('wrong-parent',{Hid:undefined},'pdf-page.type',[patch(a,5,{Hid:name('Yes')})]);
            break;
        }
        case 'Parent':
            for(const [label,Parent] of [['omit',undefined],['wrong-owner',ref(1)],['type',false],['direct',dict({})]])
                check(label,{Parent},'pdf-pages.invalid-field');
            break;
        case 'PieceInfo':
            bad();omit();
            check('missing-date',{LastModified:undefined},'pdf-page.last-modified');
            check('invalid-date',{LastModified:'D:20260230'},'pdf-page.last-modified');
            evidence.date=fields.LastModified;
            assert.deepEqual(get(after,n).LastModified,fields.LastModified);
            break;
        case 'StructParents': {
            assert.equal(declared,0);
            check('missing',{StructParents:undefined},'pdf-page.missing-required');
            check('wrong-page',{StructParents:1},'pdf-page.owner');
            check('missing-key',{StructParents:7000},'pdf-page.mapping');
            check('type',{StructParents:false},'pdf-page.value');
            const plain=check('without-content',{StructParents:undefined,Contents:undefined});
            assert.equal(page(plain).contents.length,0);
            break;
        }

        case 'TemplateInstantiated': {
            assert.equal(declared.value,'InspectionSlip');
            assert.deepEqual(resources(after.model).templateInstantiations,[{pageNumber:1,template:'InspectionSlip'}]);
            check('missing',{TemplateInstantiated:undefined},'pdf-page.missing-required');
            check('unknown',{TemplateInstantiated:name('Other')},'pdf-page.name');
            check('type',{TemplateInstantiated:'InspectionSlip'},'pdf-page.name');
            check('ordinary',{TemplateInstantiated:undefined},undefined,[patch(a,1,{Names:undefined})]);
            const pages=patch(a,1,{Names:dict({Pages:dict({Names:['InspectionSlip',ref(3)]})})});
            check('page-name',{},undefined,[pages]);
            check('unnamed-page',{TemplateInstantiated:undefined},'pdf-page.missing-required',[pages]);
            for(const k of ['Parent','B']) check('template-'+k,{},'pdf-page.template',[patch(a,10,{[k]:k==='B'?[]:ref(2)})]);
            break;
        }
        case 'Tabs': {
            const mode=t=>tabs(t.model,new Map()).find(x=>x.pageNumber===1)?.mode;
            assert.equal(mode(after),'S');
            check('type',{Tabs:'C'},'pdf-page.mode');
            check('wrong',{Tabs:name('T')},'pdf-page.mode');
            assert.equal(mode(omit()),undefined);
            for(const value of ['R','C','S','W','A']) {
                const extended=['A','W'].includes(value);
                const update={Tabs:name(value)};
                if (extended) {
                    check('disabled-'+value,update,'pdf-page.mode');
                    const Extensions=dict({ADBE:dict({BaseVersion:name('1.7'),ExtensionLevel:3})});
                    assert.equal(mode(check('extension-'+value,update,undefined,[patch(a,1,{Extensions})])),value);
                }
                assert.equal(mode(check('supported-'+value,update,undefined,[],extended?'2.0':'1.7')),value);
            }
            for(const [file,value,target] of [['F003','W','2.0'],['F178','R','1.5']]) {
                const s=open(file+'.pdf',source(file));
                try {
                    assert.ok(s.apply({operation:'setPageTabOrder',pageNumber:1,mode:value}).changed);
                    assert.ok(s.undo() && s.redo());
                    const bytes=store(code+'-order-'+file,s.serialize());s.close();
                    const saved=strict(bytes);
                    assert.equal(saved.source.effectiveVersion,target);assert.equal(mode(saved),value);
                } catch(err){s.close();throw err;}
            }
            break;
        }
        case 'MediaBox':case 'Rotate':case 'Resources': {
            const values={MediaBox:[0,0,411,288],Rotate:270,Resources:dict({ProcSet:[name('PDF')]})};
            const read=t=>page(t).inheritance.attributes[key];
            evidence.source=read(after);
            assert.equal(evidence.source.inherited,true);assert.deepEqual(evidence.source.objectRef,ref(2));
            const local=patch(a,3,{[key]:values[key]});
            const replaced=check('shadow',{},undefined,[local]);
            assert.equal(read(replaced).inherited,false);
            assert.deepEqual(read(replaced).objectRef,ref(3));
            const detached=check('omit',{[key]:undefined},undefined,a.model.getPages().map(p=>
              patch(a,p.pageRef.objectNumber,{[key]:declared})));
            assert.ok(!read(detached).inherited);
            if (key==='Rotate') {
                assert.equal(page(check('default',{Rotate:undefined})).rotation,0);
                check('wrong',{Rotate:89},'pdf-page.angle');
                check('type',{Rotate:false},'pdf-page.angle');
                assert.equal(page(check('negative',{Rotate:-90})).rotation,270);
            } else if(key==='MediaBox') {
                check('type',{MediaBox:false},'pdf-page.rectangle');
                check('short',{MediaBox:[0,0,400]},'pdf-page.rectangle');
            } else bad();
            break;
        }
        default:assert.fail(key);
    }
    save(code,{code,file,owner:n,key,declared,source:a.objectNodes.get(n+' 0').source,cases,evidence});
});

after(() => verify('page-owners', out));
