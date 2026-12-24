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
import {out, engine, sample} from './support/runtime.mjs';
import {dict, obj, name, ref} from './support/standard-session.mjs';
import {variants, props, replace} from './support/standard-variants.mjs';
const {extractPdfCatalogResources:catalog}=await engine('document/pdfCatalogResources');
const {readPdfAstField:read}=await engine('document/pdfAstFields');
const selected=r=>({strictFields:true,fieldRules:[r]});
function status(a,rule){
    const {origin,version,raw,indirect,type,triggered,value}=read(a,rule);
    assert.ok(origin);
    return {origin,version,raw,indirect,type,triggered,value};
}
for(const [code,key] of [['18-002','D'],['18-010','View']]){
    const isView=key==='View';
    const collection=(id,file,n,path)=>{
        const rule={owner:ref(n),path:[...path,key],required:false,minVersion:1.7,fileRole:'collection',
            ...isView?{defaultValue:name('D'),alternatives:[{type:'name'}]}:{alternatives:[{type:'string'}]}};
        return variants(id,file,[n],selected(rule),a=>{
            const {view,initialDocument,encryptedWrapper}=catalog(a.model).collection;
            return {view,initialDocument,encryptedWrapper,...status(a,rule)};
        });
    };
    {
        const {base,run,finish}=collection(code,'F009',12,[]);
        const set=v=>replace(base,12,[key],v);
        run('next',[set(isView?name('T'):'berth-b.csv')],null,(_,s)=>assert.ok(!s.triggered&&!s.encryptedWrapper));
        run('omit',[set(undefined)],null,(_,s)=>assert.equal(isView?s.view:s.origin,isView?'D':'absent'));
        run('wrong',[set(isView?'D':name('D'))],'pdf-field.type');
        run('mismatch',[set(isView?name('Z'):'nonexistent.pdf')],'pdf-field.value');
        if(isView){
            run('no-navigator',[set(name('C'))],'pdf-field.value');
            run('ordinary-hidden',[set(name('H'))],null,(_,s)=>assert.equal(s.encryptedWrapper,undefined));
        }
        finish();
    }
    {
        const {base,run,finish}=collection(code+'-wrapper','F035',1,['Collection']);
        const set=v=>replace(base,1,['Collection',key],v);
        run('retention',[replace(base,1,['Lang'],'en-US')],null,(_,s)=>{
            assert.ok(s.triggered);
            assert.deepEqual(s.encryptedWrapper,{count:1,initialPayload:true,hidden:true});
        });
        run('missing',[set(undefined)],'pdf-field.missing-required');
        run('value',[set(isView?name('D'):'missing.pdf')],'pdf-field.value');
        run('wrong-type',[set(isView?'H':name('Dispatch'))],'pdf-field.type');
        finish();
    }
    if(isView){
        const {base,run,finish}=collection('18-010-navigator','F185',49,[]);
        run('traditional',[replace(base,49,['View'],name('T'))]);
        run('no-extension',[replace(base,base.model.trailer.entries.Root.objectNumber,['Extensions'],undefined)],'pdf-field.value');
        run('no-resource',[replace(base,49,['Navigator'],undefined)],'pdf-field.value');
        run('pdf2',[replace(base,base.model.trailer.entries.Root.objectNumber,['Version'],name('2.0'))]);
        finish();
    }
}
const archival=sample('pdf-archival-pdf-a-3b-3ed63d950f908.pdf');
for(const [code,key,required] of [['18-079','AFRelationship',false],['21-019','AFRelationship',true],['21-023','EF',true]]){
    const relationships=key==='AFRelationship';
    const selection=(id,file,n)=>{
        const rule={owner:ref(n),path:[key],required,minVersion:2,extension:{profile:'PDF/A-3',baseVersion:'1.7'},
            ...(relationships?{fileRole:'relationship',alternatives:[{type:'name'}],defaultValue:name('Unspecified')}:
                {fileRole:'embedded',alternatives:[{type:'dictionary'}]})};
        return variants(id,file,[n],selected(rule),a=>status(a,rule));
    };
    const {base,run,finish}=selection(code,'F004',12);
    const set=v=>replace(base,12,[key],v);
    run('omit',[set(undefined)],required?'pdf-field.missing-required':null,(_,s)=>{
        if(!required)assert.equal(s.value.value,'Unspecified');
    });
    run('wrong',[set('Data')],'pdf-field.type');
    if(relationships){
        for(const role of ['Source','Alternative','Unspecified','Supplement','FormData','Schema'])
            run(role,[set(name(role))]);
        run('indirect',[set(ref(150)),obj(150,name('Supplement'))],null,(_,v)=>assert.ok(v.indirect));
        run('unsupported',[set(name('Unknown'))],'pdf-field.value');
        run('without-EP',[set(name('EncryptedPayload'))],'pdf-field.value');
        run('without-type',[set(name('C2PA_Manifest'))],'pdf-field.value');
        // Role and MIME only, no payload authenticity or signing assertion.
        run('manifest-metadata',[set(name('C2PA_Manifest')),replace(base,11,['Subtype'],name('application/c2pa'))]);
        const payload=selection(code+'-payload','F035',6);
        payload.run('other-field',[replace(payload.base,6,['Desc'],'Payload wrapper')],null,(_,r)=>assert.equal(r.value.value,'EncryptedPayload'));
        payload.finish();
    }else{
        const link=props(base,12).EF.entries.F;
        run('F',[set(dict({F:link}))]);
        run('UF',[set(dict({UF:link}))]);
        run('reference',[set(ref(150)),obj(150,dict({F:link,UF:link}))]);
        run('empty',[set(dict({}))],'pdf-field.value');
        run('wrong-target',[set(dict({F:ref(1)}))],'pdf-field.value');
        run('wrong-entry',[set(dict({F:'csv'}))],'pdf-field.value');
    }
    finish();
    const old=selection(code+'-archive',archival,6);
    old.run('retain',[replace(old.base,6,['Desc'],'Reference attachment')]);
    old.run('no-profile',[replace(old.base,1,['Metadata'],undefined)],'pdf-field.version');
    if(relationships)old.run('later-role',[replace(old.base,6,[key],name('Schema'))],'pdf-field.value');
    old.finish();
}

after(() => verify('variants', out));
