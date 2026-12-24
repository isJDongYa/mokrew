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
import assert from 'node:assert/strict';
import {out, engine, sample, compile} from './support/runtime.mjs';
import {apply, dict, ref, name, obj} from './support/standard-session.mjs';
import {replace, props, value, variants, tree, source} from './support/standard-variants.mjs';

const {readPdfAstField:read}=await engine('document/pdfAstFields');
const {writePdfWithFullCrossReference:fresh}=await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const typed=stem=>sample('pdf-typed-parent-'+stem+'.pdf');
const mixed=typed('7de87abaf68e1e'),generic=typed('c43d9f201a84da'),dpm=typed('e6dd4df097d70b');
const dictionary={type:'dictionary'};
const extension=(level,revision)=>dict({ISO_:[dict({Type:name('DeveloperExtensions'),BaseVersion:name('2.0'),
    ExtensionLevel:level,ExtensionRevision:revision})]});
const opts=rule=>({fieldRules:[rule],strictFields:true});
function open(code,file,rule,more=[]){
    return variants(code,file,[rule.owner.objectNumber,...more],opts(rule),a=>{
        const v=read(a,rule);
        assert.ok(v.origin);
        return {origin:v.origin,value:v.raw,type:v.type,indirect:v.indirect,version:v.version,preservationOnly:v.preservationOnly};
    });
}
function update(bytes,edit){
    const a=tree(bytes);
    return compile(apply(a,{objects:edit(a)}));
}
for(const [id,file,n,key] of [
    ['21-093',dpm,3,'Mail_CopyNumber'],['21-097',mixed,13,'LocalData'],
    ['21-099','F098',5,'Private'],['21-400',generic,6,0],['21-401',generic,7,'XXNote'],
]){
    const privateData=id==='21-099',universal=id>='21-400',mail=id==='21-093';
    const rule={owner:ref(n),path:privateData?[key]:['XXValue',key],required:false,
        minVersion:mail?2:universal?1.2:1.3,...(mail?{extension:{profile:'PDF/VT',baseVersion:'1.6'}}:{}),
        alternatives:[{type:'array'},{type:'boolean'},dictionary,...(universal?[{type:'null'}]:[{type:'integer'}]),
            {type:'name'},{type:'number'},...(mail?[{type:'date'},{type:'string-text'}]:[{type:'stream',indirect:'required'},{type:'string'}])]};
    const {base,run,finish}=open(id,file,rule);
    const set=v=>replace(base,n,rule.path,v);
    const items=[['array',[1,true,dict({Code:'XY'})]],['boolean',true],['dictionary',dict({XXValue:[2,3]})],
        ['name',name('Proof')],['number',12.25]];
    if(!universal)items.push(['integer',27]);
    if(mail)items.push(['date','D:20260424103000Z'],['string-text','Review']);
    else items.push(['string','Job 372']);
    for(const [type,x] of items)run(type,[set(x)],null,(_,r)=>assert.equal(r.type,type));
    if(universal)run('null',[set(null)],null,(_,r)=>assert.equal(key===0?r.type:r.origin,key===0?'null':'absent'));
    const s=obj(64,{kind:'stream',dict:dict({Length:4}),data:Buffer.of(10,20,99,30)});
    run('stream',[set(ref(64)),s],mail?'pdf-field.type':null,(_,r)=>{if(!mail)assert.ok(r.indirect && r.type==='stream')});
    run('omit',[set(undefined)],null,(_,r)=>assert.equal(r.origin,'absent'));
    if(mail){
        run('legacy',[replace(base,1,['Version'],undefined)],'pdf-field.version');
    }
    finish();
}
for(const [code,file,n,key,type] of [
    ['14-828',typed('918aeddfc6c06c'),3,'Active','stream'],
    ['19-154',mixed,8,0,'dictionary'],
    ['19-168',mixed,9,0,'dictionary']
]){
    const direct=code==='19-154';
    const rule={owner:ref(n),path:['XXValue',key],required:false,minVersion:1.3,preserveFrom:2,
        alternatives:[{type,...(!direct?{indirect:'required'}:{})}]};
    const {base,run,finish}=open(code,file,rule,[1]);
    const before=read(base,rule);
    assert.ok(before.preservationOnly);
    const set=v=>replace(base,n,rule.path,v);
    run('retain',[replace(base,1,['Lang'],'en-US')],null,(_,r)=>assert.ok(r.preservationOnly));
    run('omit',[set(undefined)],null,(_,r)=>assert.equal(r.origin,'absent'));
    run('type',[set(1)],'pdf-field.type');
    const other=direct?{...before.value,entries:{...before.value.entries,AU:'https://example.invalid/second'}}:ref(64);
    const edits=[set(other),...(direct?[]:[obj(64,before.value)])];
    assert.throws(()=>apply(base,{objects:edits}),{code:'pdf-field.preservation-only'});
    const older=update(file,a=>[replace(a,1,['Version'],undefined)]);
    const legacy=open(code+'-17',older,rule);
    legacy.run('old-edit',edits,null,(_,r)=>assert.ok(r.version===1.7&&!r.preservationOnly));
    if(!direct && type==='dictionary')legacy.run('wrong-form',[set(before.value)],'pdf-field.reference-form');
    legacy.finish();
    finish();
}
{
    const rule={owner:ref(3),path:['XXValue',0],required:false,minVersion:1,
        alternatives:[{type:'dictionary',child:{key:'Subtype'}}],indirectSince:1.7};
    const {base,run,finish}=open('19-030',generic,rule,[9]);
    const direct=replace(base,3,rule.path,value(base,9));
    run('direct',[direct],'pdf-field.reference-form');
    run('redirect',[replace(base,3,rule.path,ref(25)),obj(25,value(base,9))]);
    run('absent',[replace(base,3,rule.path,undefined)]);
    run('wrong-child',[replace(base,3,rule.path,ref(1))],'pdf-field.value');
    const pre=fresh([...base.model.objects.values()].map(e=>obj(e.objectNumber,e.value)),{Root:ref(1)},'1.6');
    const old=open('19-030-16',pre,rule);
    old.run('inline',[direct],null,(_,r)=>assert.ok(!r.indirect && r.version===1.6));
    old.finish();
    finish();
}

const {pdfDigestPreference,pdfRequirementElement}=await engine('document/pdfAstFields');
{
    const bytes=typed('17a5a429824631');
    const rule=pdfDigestPreference({owner:ref(3),path:['XXValue',0]});
    const {base,run,finish}=open('19-080',bytes,rule,[1]);
    const set=v=>replace(base,3,rule.path,v);
    for(const key of ['SHA384','SHA512','RIPEMD160'])run(key,[set(name(key))]);
    run('type',[set('SHA256')],'pdf-field.type');
    run('other',[set(name('Unknown'))],'pdf-field.value');
    for(const key of ['SHA3-256','SHA3-384','SHA3-512','SHAKE256']){
        run('disabled-'+key,[set(name(key))],'pdf-field.value');
        run('enabled-'+key,[set(name(key)),replace(base,1,['Extensions'],extension(32001,':2022'))]);
    }
    run('other-extension',[set(name('SHA3-256')),replace(base,1,['Extensions'],extension(24064,'1:2023'))],'pdf-field.value');
    run('wrong-revision',[set(name('SHA3-256')),replace(base,1,['Extensions'],extension(32001,':2020'))],'pdf-field.value');
    run('absent',[replace(base,3,['XXValue'],[])]);
    assert.throws(()=>apply(base,{objects:[set(name('SHA1'))]}),{code:'pdf-field.preservation-only'});
    finish();
    const old=update(bytes,a=>[replace(a,1,['Version'],undefined)]);
    const legacy=open('19-080-legacy',old,rule,[1]);
    legacy.run('then',[set(name('SHA1'))],null,(_,r)=>assert.equal(r.preservationOnly,false));
    legacy.finish();
    const historic=update(bytes,a=>[set(name('SHA1'))]);
    const preserved=open('19-080-preserved',historic,rule);
    assert.equal(read(preserved.base,rule).preservationOnly,true);
    preserved.run('adjacent',[replace(preserved.base,3,['XXValue'],[name('SHA1'),name('SHA256')])]);
    preserved.finish();
}
{
    const file=typed('981abbfc70729c');
    const rule=pdfRequirementElement({owner:ref(4),path:['XXValue',0]});
    const {base,run,finish}=open('19-145',file,rule,[1]);
    const set=v=>replace(base,4,rule.path,v);
    const item=what=>dict({Type:name('Requirement'),S:name(what)});
    for(const key of ['OCInteract','OCAutoStates','AcroFormInteract','Navigation','Markup','3DMarkup','Multimedia','U3D','PRC',
        'Action','EnableJavaScripts','Attachment','AttachmentEditing','Collection','CollectionEditing','DigSigValidation',
        'DigSig','DigSigMDP','RichMedia','Geospatial2D','Geospatial3D','DPartInteract','SeparationSimulation','Transitions',
        'Encryption','glTF']){
        const v=item(key);
        if(key==='glTF')Object.assign(v.entries,{V:name('2.0'),Penalty:75});
        run(key,[set(v)]);
    }
    for(const key of ['JS','NoOp'])run(key,[set(dict({Type:name('ReqHandler'),S:name(key)}))]);
    run('without-extension',[set(item('STEP'))],'pdf-field.value');
    run('STEP',[set(item('STEP')),replace(base,1,['Extensions'],extension(24064,'1:2023'))]);
    run('later',[replace(base,1,['Version'],undefined)],'pdf-field.value');
    run('older',[set(item('EnableJavaScripts')),replace(base,1,['Version'],undefined)]);
    run('absent',[set(undefined)]);
    run('wrong',[set(false)],'pdf-field.type');
    run('no-key',[set(dict({}))],'pdf-field.value');
    finish();
}
{
    // Empty inert attachment. No media or scripts are executed.
    const file='F186';
    const script=ref(50),payload=ref(51);
    const spec=dict({Type:name('Filespec'),F:'empty.js',UF:'empty.js',EF:dict({F:payload,UF:payload})});
    const path=['RichMediaSettings','Activation','Scripts'];
    const full=update(source(file),a=>[
        replace(a,18,path,[script]),
        replace(a,15,['Names'],['empty.js',script,...props(a,15).Names]),
        obj(50,spec),obj(51,{kind:'stream',dict:dict({Type:name('EmbeddedFile'),Length:0}),data:Buffer.alloc(0)}),
    ]);
    assert.deepEqual(sample('pdf-linked-empty-asset-a9236f37d1c30.pdf'),full);
    const rule={owner:ref(18),path:[...path,0],required:false,assetTree:{owner:ref(16),path:['Assets']},
        minVersion:2,extension:{prefix:'ADBE',baseVersion:'1.7',levels:[3,5,8]},
        alternatives:[{type:'dictionary',indirect:'required',child:{key:'Type',equals:'Filespec'}}]};
    const {base,run,finish}=open('19-096',full,rule,[1,15,16,50,51]);
    run('sibling',[replace(base,50,['Desc'],'Local resource')]);
    run('without-link',[replace(base,15,['Names'],props(base,15).Names.slice(2))],'pdf-field.tree');
    run('same-value-distinct-owner',[replace(base,18,path,[ref(52)]),obj(52,spec)],'pdf-field.tree');
    run('direct',[replace(base,18,path,[spec])],'pdf-field.reference-form');
    run('type',[replace(base,18,path,['empty.js'])],'pdf-field.type');
    run('absent',[replace(base,18,path,[])]);
    run('no-extension',[replace(base,1,['Extensions'],undefined)],'pdf-field.version');
    const {Extensions,...catalog}=props(base,1);
    run('native',[obj(1,dict({...catalog,Version:name('2.0')}))]);
    finish();
}

after(() => verify('variants', out));
