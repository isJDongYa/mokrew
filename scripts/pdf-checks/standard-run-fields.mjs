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
import {ref, name, dict, obj} from './support/standard-session.mjs';
import {variants, replace, props, value} from './support/standard-variants.mjs';
import {partRules} from './support/standard-part-rules.mjs';
const {readPdfAstField:read}=await engine('document/pdfAstFields');
const {pdfDocumentPartIndex:index}=await engine('document/pdfDocumentPartStructure');
function test(code,file,rule,more=()=>({})){
    return variants(code,file,[rule.owner.objectNumber],{strictFields:true,fieldRules:[rule]},a=>{
        const {version,raw,origin,triggered,indirect,type,value,preservationOnly}=read(a,rule);
        assert.ok(origin);
        return {version,raw,origin,triggered,indirect,type,value,preservationOnly,...more(a)};
    });
}
const missing='pdf-field.missing-required',wrong='pdf-field.type',bad='pdf-field.value';
for(const [code,key] of [['18-050','DParts'],['18-053','Start'],['18-056','NodeNameList']]){
    const rule=partRules[key],owner=rule.owner.objectNumber;
    const {base,run,finish}=test(code,'F196',rule,a=>{
        const {pageLinks,issues,nodes}=index(a.model).snapshot;
        assert.equal(pageLinks.length,2);
        assert.ok(pageLinks.every(p=>p.verified));
        assert.deepEqual(issues,[]);
        return {pageLinks,groups:nodes[0].childGroups,names:nodes.map(n=>n.levelName)};
    });
    const set=v=>replace(base,owner,rule.path,v);
    run('no-profile',[replace(base,1,['Metadata'],undefined)],'pdf-field.version');
    run('omit',[set(undefined)],missing);
    run('type',[set(8)],wrong);
    if(key==='DParts'){
        run('regroup',[set([[ref(5)],[ref(6)]])],null,(_,x)=>assert.equal(x.groups.length,2));
        run('empty',[set([])],bad);
        run('direct-entry',[set([[value(base,5),ref(6)]])],bad);
        run('wrong-parent',[replace(base,6,['Parent'],ref(3))],bad);
        run('flat',[set([ref(5),ref(6)])],bad);
    }
    if(key==='Start'){
        run('same-page',[replace(base,6,['End'],ref(8))],null,(_,x)=>assert.ok(x.indirect&&x.triggered));
        run('wrong-target',[set(ref(3))],bad);
        run('direct',[set(value(base,8))],'pdf-field.reference-form');
    }
    if(key==='NodeNameList'){
        run('change',[set([name('Print'),name('Bill')])],null,(_,x)=>{
            assert.ok(x.triggered);
            assert.deepEqual(x.names,['Print','Bill','Bill']);
        });
        run('bad-name',[set([name('Print'),'Job'])],bad);
        run('indirect',[set([name('Print'),ref(120)]),obj(120,name('Item'))]);
    }else{
        const other=key==='DParts'?6:4,alt={...rule,owner:ref(other)};
        const t=test(code+'-other','F196',alt);
        t.run('absent',[replace(t.base,other,['DPM'],dict({Note:'Optional'}))],null,(_,x)=>assert.equal(x.origin,'absent'));
        t.finish();
    }
    finish();
}
{
    const rule={...partRules.Trapped,owner:ref(16)};
    const {base,run,finish}=test('21-119','F196',rule);
    const set=v=>replace(base,16,['Trapped'],v);
    assert.ok(['True','False','Unknown'].includes(props(base,16).Trapped.value));
    for(const v of ['True','False','Unknown'])run(v,[obj(16,dict({...props(base,16),Title:'Review '+v,Trapped:name(v)}))],null,(_,x)=>assert.equal(x.value.value,v));
    run('absent',[set(undefined)],null,(_,x)=>assert.deepEqual(x.value,name('Unknown')));
    run('boolean',[set(false)],wrong);
    run('wrong-name',[set(name('UnknownValue'))],bad);
    run('pdf2',[replace(base,1,['Version'],name('2.0'))],null,(_,x)=>assert.ok(x.preservationOnly));
    finish();
}
{
    const rule=partRules.ISO_;
    const {base,run,finish}=test('21-140','F030',rule);
    const set=v=>replace(base,1,rule.path,v);
    const version=replace(base,1,['Version'],name('2.0'));
    const modern=v=>obj(1,dict({...version.value.entries,Extensions:dict({...props(base,1).Extensions.entries,ISO_:v})}));
    const old={Type:name('DeveloperExtensions'),BaseVersion:name('2.0'),ExtensionLevel:32004};
    run('legacy',[set(dict(old))]);
    run('legacy-array',[set([dict(old)])],'pdf-field.version');
    run('indirect',[set(ref(120)),obj(120,dict(old))],'pdf-field.reference-form');
    run('invalid',[set(name('ISO'))],wrong);
    run('modern-incomplete',[modern(dict(old))],bad);
    run('empty',[modern([])],bad);
    const known=[[32001,45874,':2022'],[32002,45875,':2022'],[32003,45876,':2023'],[32004,45877,':2024'],
        [24064,77686,'1:2023'],[32007,45880,'1:2024']].map(([ExtensionLevel,publication,ExtensionRevision])=>
            dict({...old,ExtensionLevel,ExtensionRevision,URL:'https://www.iso.org/standard/'+publication+'.html'}));
    run('dictionary',[modern(known[0])]);
    run('array',[modern(known)]);
    run('indirect-member',[modern([ref(120)]),obj(120,known[0])],bad);
    for(const [field,v] of Object.entries({URL:known[5].entries.URL,ExtensionRevision:':2024',Type:name('Developer'),
        ExtensionLevel:999,BaseVersion:name('1.7')})){
        run(field,[modern([dict({...known[0].entries,[field]:v})])],bad);
    }
    finish();
}

after(() => verify('variants', out));
