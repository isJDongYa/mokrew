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
import {join} from 'node:path';
import {after} from 'node:test';
import {verify} from './support/standard-verify.mjs';
import assert from 'node:assert/strict';
import {fixtures, out, engine, save, sha, compile} from './support/runtime.mjs';
import {ref, dict, name, obj, entries, patch, strict, store, apply} from './support/standard-session.mjs';
import {authenticate, history, detail, controls} from './support/standard-protected-session.mjs';
const {pdfEncryptionRequirementRules:rules}=await engine('document/pdfAstFields');
const {decodePdfStreamData:decode}=await engine('filters/pdfFilters');

const reqAddress={owner:ref(1),path:['Requirements',0]};
const requirements=rules(reqAddress);
const req=await history('F034',{operation:'setRequirementPenalty',index:0,penalty:50},(ast,changed)=>{
    const record=Object.fromEntries(requirements.map(r=>[r.path.at(-1),detail(ast,r)]));
    assert.ok(Object.values(record).every(v=>v.version===2&&v.origin==='local'&&v.source));
    assert.deepEqual(record.Encrypt.raw,ast.model.trailer.entries.Encrypt);
    assert.equal(record.Encrypt.value.value,'Standard');
    assert.equal(record.Penalty.value,changed?50:30);
    assert.equal(record.Type.value.value,'Requirement');
    assert.equal(record.S.value.value,'Encryption');
    assert.equal(record.V.value.value,'2.0');
    assert.equal(record.RH.value[0].entries.S.value,'NoOp');
    return record;
});
const reqs=entries(req.initial,1).Requirements;
const fields=reqs[0].entries;
for(const rule of requirements){
    const key=rule.path.at(-1);
    const values=[['omitted',undefined,rule.required?'pdf-field.missing-required':Object.hasOwn(rule,'defaultValue')?'default':'absent'],
        ['type',false,'pdf-field.type']];
    if(key==='Penalty')values.push(['lower',0,'local'],['upper',100,'local'],['negative',-1,'pdf-field.value'],['large',101,'pdf-field.value']);
    if(key==='V')values.push(['dictionary',dict({ADBE:dict({BaseVersion:name('1.7'),ExtensionLevel:3})}),'local']);
    if(key==='RH')values.push(['dictionary',fields.RH[0],'local'],['no-handler',dict({}),'pdf-field.value']);
    if(key==='S'||key==='Type')values.push(['value',name('Invalid'),'pdf-field.value']);
    if(key==='Encrypt')values.push(['no-filter',dict({}),'pdf-field.value']);
    const cases=await controls('F034',req.source,req.initial,rule,value=>{
        const next={...fields,[key]:value};
        if(value===undefined)delete next[key];
        return patch(req.initial,1,{Requirements:[dict(next)]});
    },values);
    if(key==='Penalty')assert.equal(cases[0].entry.value,100);
    if(key==='RH')assert.deepEqual(cases[0].entry.value,[]);
    save('req-'+key,{rule,cases});
}

const title=id=>({operation:'setMetadata',values:{Title:'Assessed '+id}});
const appearance={owner:ref(12),path:['AP','R'],required:false,minVersion:1.2,
    defaultFrom:{owner:ref(12),path:['AP','N']},
    alternatives:[{type:'dictionary',minVersion:1.3},{type:'stream',indirect:'required'}]};
const forms=await history('F032',title('F032'),(ast,changed)=>{
    const entry=detail(ast,appearance);
    assert.deepEqual(entry.raw,dict({AM:ref(45),Off:ref(46)}));
    for(const ref of Object.values(entry.raw.entries))assert.equal(ast.model.resolve(ref).dict.entries.Subtype.value,'Form');
    const info=entries(ast,27);
    assert.equal(info.Trapped.value,'False');
    if(changed)assert.equal(info.Title,'Assessed F032');
    return {entry,trapped:info.Trapped};
});
const appearances=entries(forms.initial,12).AP.entries;
const variants=[['omitted',undefined,'default'],['type',false,'pdf-field.type'],['stream',ref(45),'local']];
const ap=await controls('F032',forms.source,forms.initial,appearance,value=>{
    const next={...appearances,R:value};
    if(value===undefined)delete next.R;
    return patch(forms.initial,12,{AP:dict(next)});
},variants);
assert.deepEqual(ap[0].entry.value,appearances.N);
save('appearance',{rule:appearance,cases:ap});

const encrypted=await history('F132',title('F132'),(ast,changed)=>{
    const stream=ast.model.resolve(ref(6));
    assert.ok(!stream.dict.entries.Filter);
    if(changed)assert.equal(ast.model.resolve(ast.model.trailer.entries.Info).entries.Title,'Assessed F132');
    return {plain:sha(stream.data)};
});
const raw=strict(encrypted.source);
const filters=Object.keys(entries(raw,3).CF.entries);
assert.ok(filters.includes('DefaultCryptFilter'));
const lockedRule=(key)=>({owner:ref(6),path:['DecodeParms',key],required:false,minVersion:1.5,
    ...(key==='Name'?{defaultValue:name('Identity')}:{}),
    alternatives:[{type:'name',values:key==='Name'?[...filters,'Identity']:['CryptFilterDecodeParms']}]});
// Only test map membership on the locked representation. Re-labelling the
// bytes of an Identity stream as ciphertext would make an invalid specimen.
{
    const stream=raw.model.resolve(ref(6));
    const e=stream.dict.entries,rule=lockedRule('Name');
    const switchTo=filter=>apply(raw,{objects:[obj(6,{...stream,dict:dict({...e,
        DecodeParms:dict({...e.DecodeParms.entries,Name:name(filter)})})})]},[rule]);
    const mapped=detail(switchTo('DefaultCryptFilter'),rule);
    assert.equal(mapped.value.value,'DefaultCryptFilter');
    assert.throws(()=>switchTo('Unknown'),e=>e.code==='pdf-field.value');
    assert.throws(()=>compile(switchTo('DefaultCryptFilter')),/authenticated editing context/);
    save('F132-keymap',{filters,mapped,unknownRejected:true,noUnauthenticatedWrite:true});
}
for(const key of ['Name','Type']){
    const rule=lockedRule(key);
    const before=detail(raw,rule),after=detail(strict(encrypted.result),rule);
    assert.equal(before.origin,'local');
    assert.deepEqual(before.value,after.value);
    assert.equal(before.value.value,key==='Name'?'Identity':'CryptFilterDecodeParms');
    const literal='/'+key+' /'+before.value.value;
    const begin=before.source.objectSpan.startOffset;
    const offset=encrypted.source.indexOf(literal,begin);
    assert.ok(offset>=begin && offset+literal.length<=before.source.objectSpan.endOffset);
    const cases=[];
    for(const [label,token,error] of [['omit','',undefined],['type','/'+key+' 12','pdf-field.type'],['value','/'+key+' /Unknown','pdf-field.value']]){
        const data=Buffer.from(encrypted.source);
        data.write(token.padEnd(literal.length),offset,'ascii');
        const tag='F132-'+key+'-'+label;
        const physical=store(tag,data);
        const parsed=strict(physical);
        const info=detail(parsed,rule);
        const stream=parsed.model.resolve(ref(6));
        if(error){
            assert.equal(info.diagnostic?.code,error);
            assert.throws(()=>apply(parsed,{objects:[]},[rule]),e=>e.code===error);
            await assert.rejects(()=>authenticate('F132',physical),/crypt filter|crypt parameters|certificate|decrypt/i);
        }else{
            const opened=await authenticate('F132',physical);
            if(key==='Name')assert.equal(info.value.value,'Identity');
            else assert.equal(info.origin,'absent');
            assert.deepEqual(decode(stream.data,stream.dict),opened.model.resolve(ref(6)).data);
        }
        cases.push({tag,hash:sha(physical),info,error,offset});
    }
    save('crypt-'+key,{rule,before,after,cases});
}
console.log('PASS authenticated requirement, appearance and explicit Crypt controls');

after(() => verify('protected-members', out, join(fixtures, 'certificate-85')));
