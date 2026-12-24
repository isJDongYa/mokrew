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
import {out, engine} from './support/runtime.mjs';
import {obj, ref, dict, name, apply} from './support/standard-session.mjs';
import {props, value, variants, replace} from './support/standard-variants.mjs';

const {readPdfAstField:field}=await engine('document/pdfAstFields');
const {resolvePdfEmbeddedNavigation:navigate}=await engine('document/pdfEmbeddedNavigation');
const {readPdfLegacySound:sound}=await engine('document/pdfLegacySound');
const {extractPdfLogicalStructure:structure}=await engine('document/pdfLogicalStructure');
const selected=rules=>({fieldRules:rules,strictFields:true});
const proof=(a,rule)=>{
    const {version,origin,raw,indirect,value,active,type,triggered,preservationOnly}=field(a,rule);
    assert.ok(origin);
    return {version,origin,raw,indirect,value,active,type,triggered,preservationOnly};
};

for(const [id,file,number,page] of [['16-006','F136',99,93],['21-261','F003',20,5]]){
    const owner=ref(number);
    const rule={owner,path:['K','Pg'],required:false,minVersion:1.3,
        requiredUnlessPresent:{owner,path:['Pg']},
        alternatives:[{type:'dictionary',indirect:'required',child:{key:'Type',equals:'Page'}}]};
    const {base,run,finish}=variants(id,file,[number,page],selected([rule]),a=>{
        const prop=field(a,rule);
        return {source:prop.origin,triggered:prop.triggered,selected:prop.raw??props(a,number).Pg,
            page:a.model.getPages().find(p=>p.pageRef.objectNumber===page).pageNumber,
            element:structure(a.model).elements.find(e=>e.id===number+':0')?.kids};
    });
    const original=props(base,number);
    const {Pg,...parent}=original;
    const {Pg:childPage,...child}=parent.K.entries;
    assert.deepEqual(Pg,ref(page));
    assert.deepEqual(Pg,childPage);
    const set=v=>replace(base,number,['K','Pg'],v);
    run('from-parent',[set(undefined)],null,(_,r)=>{assert.deepEqual(r.selected,Pg);assert.equal(r.triggered,false)});
    run('own',[obj(number,dict(parent))],null,(_,r)=>{assert.equal(r.triggered,true);assert.deepEqual(r.selected,Pg)});
    run('neither',[obj(number,dict({...parent,K:dict(child)}))],'pdf-field.missing-required');
    run('type',[set(true)],'pdf-field.type');
    run('wrong-parent',[set(base.model.trailer.entries.Root)],'pdf-field.value');
    run('direct',[set(dict({Type:name('Page')}))],'pdf-field.reference-form');
    run('stale',[set(ref(page,1))],'pdf-field.unresolved-reference');
    finish();
}
{
    const rule={owner:ref(1),path:['AcroForm','DR'],minVersion:1.2,required:false,
        alternatives:[{type:'dictionary',child:{nonEmptyDictionary:'Font'}}]};
    const {base,run,finish}=variants('21-199','F003',[1,8],selected([rule]),a=>proof(a,rule));
    const set=v=>replace(base,1,rule.path,v);
    const dr=props(base,1).AcroForm.entries.DR;
    const font=v=>dict({...dr.entries,Font:v});
    run('alias',[set(font(dict({F:ref(8),Copy:ref(8)})))]);
    run('reference',[set(font(ref(100))),obj(100,dict({F:ref(8)}))]);
    run('absent',[set(undefined)]);
    run('empty',[set(font(dict({})))],'pdf-field.value');
    run('missing-font',[set(dict({}))],'pdf-field.value');
    run('null-entry',[set(font(dict({F:null})))],'pdf-field.value');
    run('type',[set(name('Font'))],'pdf-field.type');
    finish();
}
{
    const rule={owner:ref(88),path:['Dest'],minVersion:1,required:false,excludes:['A'],
        alternatives:[{type:'array',minItems:2},{type:'name'},{type:'string'}]};
    const {base,run,finish}=variants('17-213','F048',[88,15,17],selected([rule]),a=>proof(a,rule));
    const set=v=>replace(base,88,['Dest'],v);
    const destination=props(base,15).D;
    const {Dest,...item}=props(base,88);
    run('array',[set(destination)]);
    run('named',[set(name('Calibrate')),replace(base,1,['Dests'],ref(100)),obj(100,dict({Calibrate:destination}))]);
    run('string',[set('Renamed'),replace(base,17,['Names',0],'Renamed')]);
    run('action',[obj(88,dict({...item,A:ref(15)}))]);
    run('coexist',[replace(base,88,['A'],ref(15))],'pdf-field.mutually-exclusive');
    run('empty',[set([])],'pdf-field.value');
    run('type',[set(false)],'pdf-field.type');
    finish();
}
{
    const rule={owner:ref(9),path:['Type'],minVersion:1.7,required:false,alternatives:[{type:'name',values:['CollectionItem']}]};
    const {base,run,finish}=variants('18-036','F009',[5,9],selected([rule]),a=>proof(a,rule));
    const set=v=>replace(base,9,['Type'],v);
    run('sibling',[replace(base,9,['Priority'],4)]);
    run('absent',[set(undefined)],null,(a,r)=>{assert.equal(r.origin,'absent');assert.equal(props(a,9).Station,'South berth')});
    run('wrong-name',[set(name('Collection'))],'pdf-field.value');
    run('type',[set('CollectionItem')],'pdf-field.type');
    finish();
}
{
    const condition={all:[{key:'R',equals:'C'},{not:{any:[{key:'P'},{key:'A'}]}}]};
    const rule={owner:ref(11),path:['A','T','N'],minVersion:1.6,required:false,requiredWhen:condition,
        applicableWhen:condition,catalogName:'EmbeddedFiles',alternatives:[{type:'string'}]};
    const {base,run,finish}=variants('21-362','F019',[8,11],selected([rule]),a=>proof(a,rule));
    const set=v=>replace(base,11,rule.path,v);
    const t=v=>replace(base,11,['A','T'],dict(v));
    assert.ok(navigate(base.model,1,'annot:11:0'));
    run('rename',[set('survey-archive.pdf'),replace(base,8,['Names',0],'survey-archive.pdf')],null,a=>assert.ok(navigate(a.model,1,'annot:11:0')));
    run('missing',[set(undefined)],'pdf-field.missing-required');
    run('stale',[set('old-survey.pdf')],'pdf-field.tree');
    run('type',[set(name('survey-volume.pdf'))],'pdf-field.type');
    run('parent',[t({R:name('P')})]);
    run('annotation',[t({R:name('C'),P:0,A:0})]);
    run('mixed',[t({R:name('C'),N:'survey-volume.pdf',P:0,A:0})],'pdf-field.not-applicable');
    finish();
}

const positive=Number.MIN_VALUE;
const equals=(key,target)=>({key,equals:target});
const peer=s=>equals('Symbology',s);
const baseRule={owner:ref(7),required:false,minVersion:2,extension:{prefix:'ADBE',levels:[3,5,8],baseVersion:'1.7'}};
{
    const rule={...baseRule,path:['ECC'],preserveFrom:2,requiredWhen:{any:[peer('PDF417'),peer('QRCode')]},
        alternatives:[{type:'integer',minimum:0,maximum:3,when:peer('QRCode')},
            {type:'integer',minimum:0,maximum:8,when:peer('PDF417')}]};
    const {base,run,finish}=variants('21-313','F030',[1,7],selected([rule]),a=>proof(a,rule));
    const {ECC,...rest}=props(base,7);
    const set=(sym,v)=>obj(7,dict({...rest,Symbology:name(sym),...(v!==undefined?{ECC:v}:{})}));
    for(const [sym,max] of [['PDF417',8],['QRCode',3]]){
        run(sym+'-max',[set(sym,max)]);
        run(sym+'-zero',[set(sym,0)]);
        run(sym+'-excess',[set(sym,max+1)],'pdf-field.value');
        run(sym+'-negative',[set(sym,-1)],'pdf-field.value');
        run(sym+'-missing',[set(sym)],'pdf-field.missing-required');
    }
    run('fraction',[set('QRCode',.5)],'pdf-field.type');
    run('none',[set('DataMatrix')]);
    run('other',[set('DataMatrix',0)],'pdf-field.value');
    run('no-extension',[replace(base,1,['Extensions'],undefined)],'pdf-field.version');
    run('preserve',[replace(base,1,['Version'],name('2.0'))],null,(a,r)=>{
        assert.ok(r.preservationOnly);
        assert.throws(()=>apply(a,{objects:[set('QRCode',2)]}),{code:'pdf-field.preservation-only'});
    });
    finish();
}
for(const [id,key] of [['21-322','nCodeWordCol'],['21-323','nCodeWordRow']]){
    const rule={...baseRule,path:[key],preserveFrom:1.7,defaultValue:0,memberFamily:'paperCode',alternatives:[{type:'number'}]};
    const {base,run,finish}=variants(id,'F193',[1,7],selected([rule]),a=>proof(a,rule));
    const set=v=>replace(base,7,[key],v);
    const old=proof(base,rule);
    assert.ok(old.active && old.preservationOnly);
    assert.throws(()=>apply(base,{objects:[set(14)]}),{code:'pdf-field.preservation-only'});
    run('sibling',[replace(base,7,['Caption'],'Dispatch')],null,(_,r)=>assert.deepEqual(r,old));
    run('inactive',[replace(base,7,['Symbology'],name('QRCode'))],null,(_,r)=>assert.ok(!r.active && r.value===old.value));
    run('omit',[set(undefined)],null,(a,r)=>{
        assert.equal(r.origin,'default');assert.equal(r.value,0);
        assert.throws(()=>apply(a,{objects:[set(old.value)]}),{code:'pdf-field.preservation-only'});
    });
    run('no-extension',[replace(base,1,['Extensions'],undefined)],'pdf-field.version');
    run('type',[set('3')],'pdf-field.type');
    finish();
}
for(const [key,id,file] of [['N','20-436','F023'],['PS','20-439','F047']]){
    const rule={owner:ref(9),path:['P',key],required:false,minVersion:1.6,memberFamily:'projection',
        ...(key==='N'?{requiredWhen:equals('Subtype','P'),defaultValue:0,alternatives:[
            {type:'number',minimum:0,when:equals('Subtype','O')},
            {type:'number',minimum:positive,when:equals('Subtype','P')}]}
            :{alternatives:[{type:'name'},{type:'number',minimum:positive}]})};
    const {base,run,finish}=variants(id,file,[9],selected([rule]),a=>proof(a,rule));
    const set=v=>replace(base,9,['P',key],v);
    const perspective=n=>replace(base,9,['P'],dict({Subtype:name('P'),CS:name('XNF'),FOV:45,F:100,...(n!=null?{N:n}:{})}));
    const ortho=replace(base,9,['P'],dict({Subtype:name('O'),CS:name('XNF'),N:0,F:90,OS:5,PS:name('V')}));
    assert.equal(proof(base,rule).active,true);
    run('negative',[set(-1)],'pdf-field.value');
    run('type',[set('2')],'pdf-field.type');
    run('fraction',[set(.125)]);
    run('zero',[set(0)],key==='N'?undefined:'pdf-field.value');
    run('omit',[set(undefined)],null,(_,v)=>assert.equal(v.origin,key==='N'?'default':'absent'));
    if(key==='N'){
        run('perspective',[perspective(.1)]);
        run('perspective-zero',[perspective(0)],'pdf-field.value');
        run('perspective-omit',[perspective()],'pdf-field.missing-required');
        run('automatic',[replace(base,9,['P','CS'],name('ANF'))],null,(_,v)=>assert.equal(v.active,false));
    }else{
        run('height',[set(name('V'))]);
        run('inactive',[ortho],null,(_,v)=>assert.equal(v.active,false));
    }
    finish();
}
for(const [post,file,n] of [['','F050',14],['-raw','F104',9],['-embedded','F104',30]]){
    const rule={owner:ref(n),path:['R'],minVersion:1.2,preserveFrom:2,required:false,
        requiredWhen:{not:{key:'F'}},alternatives:[{type:'number',minimum:positive}]};
    const {base,run,finish}=variants('20-537'+post,file,n===30?[n,29]:[n],selected([rule]),a=>{
        const decoded=sound(a.model,ref(n));
        return {...proof(a,rule),hz:decoded?.readUInt32LE(24),bytes:decoded?.length};
    });
    const set=v=>replace(base,n,['R'],v);
    if(n===30){
        assert.equal(proof(base,rule).origin,'absent');
        run('container',[set(24000)],null,(_,v)=>assert.equal(v.hz,8000));
        run('detached',[replace(base,n,['F'],undefined)],'pdf-field.missing-required');
    }else{
        run('omit',[set(undefined)],'pdf-field.missing-required');
        run('type',[set('44100')],'pdf-field.type');
        run('zero',[set(0)],'pdf-field.value');
        run('negative',[set(-2)],'pdf-field.value');
        if(n===14){
            assert.throws(()=>apply(base,{objects:[set(22050)]}),{code:'pdf-field.preservation-only'});
            run('preserve',[replace(base,n,['C'],ref(60)),obj(60,1)],null,(_,v)=>assert.equal(v.hz,8000));
        }else run('rate',[set(22050)],null,(_,v)=>assert.equal(v.hz,22050));
    }
    finish();
}

after(() => verify('variants', out));
