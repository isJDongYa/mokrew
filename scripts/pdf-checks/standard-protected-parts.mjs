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
import {out, save, engine} from './support/runtime.mjs';
import {ref, dict, name} from './support/standard-session.mjs';
import {history, detail, controls} from './support/standard-protected-session.mjs';
import {replace} from './support/standard-variants.mjs';
import {partRules} from './support/standard-part-rules.mjs';

const {pdfDocumentPartIndex:index}=await engine('document/pdfDocumentPartStructure');
const title=id=>({operation:'setMetadata',values:{Title:'Assessed '+id}});
for(const [id,keys] of [['F011',['DParts','Start','NodeNameList','ISO_']],['F032',['Trapped']]]){
    const {source,initial}=await history(id,title(id),(a,changed)=>{
        const record={};
        for(const key of keys){
            const item=record[key]=detail(a,partRules[key]);
            assert.equal(item.origin,'local');
            assert.equal(item.version,2);
            assert.ok(item.source);
        }
        const info=a.model.resolve(a.model.trailer.entries.Info).entries;
        if(changed)assert.equal(info.Title,'Assessed '+id);
        if(id==='F011'){
            assert.deepEqual(record.DParts.raw,[[ref(5),ref(6)]]);
            assert.deepEqual(record.Start.raw,ref(7));
            assert.deepEqual(record.NodeNameList.value,[name('Packet'),name('Desk')]);
            assert.equal(record.ISO_.value[0].entries.ExtensionLevel,32004);
            const snapshot=record.parts=index(a.model).snapshot;
            assert.equal(snapshot.nodes.length,3);
            assert.equal(snapshot.pageLinks.length,3);
            assert.ok(snapshot.pageLinks.every(link=>link.verified));
            assert.deepEqual(snapshot.issues,[]);
        }else assert.deepEqual(record.Trapped.value,name('False'));
        return record;
    });
    const missing='pdf-field.missing-required',wrong='pdf-field.type',bad='pdf-field.value';
    const iso=initial.model.catalog.entries.Extensions?.entries.ISO_?.[0];
    const cases={
        DParts:[['omit',undefined,missing],['type',false,wrong],['empty',[],bad],['page',[[ref(7)]],bad],
            ['split',[[ref(5)],[ref(6)]],'local']],
        Start:[['omit',undefined,missing],['type','page',wrong],['wrong-target',ref(1),bad],
            ['direct',dict({Type:name('Page')}),'pdf-field.reference-form'],['last',ref(8),'local']],
        NodeNameList:[['omit',undefined,'absent'],['type',name('Packet'),wrong],['string',['Desk'],bad],
            ['change',[name('Job'),name('Record')],'local']],
        // Keep the integrity extension intact in every signed MAC envelope.
        ISO_:[['dictionary',iso,'local'],['two',[iso,dict({...iso?.entries,ExtensionLevel:32001,
            URL:'https://www.iso.org/standard/45874.html',ExtensionRevision:':2022'})],'local']],
        Trapped:[['omit',undefined,'default'],['type',true,wrong],['bad',name('Invalid'),bad],
            ['change',name('True'),'pdf-field.preservation-only']],
    };
    for(const key of keys){
        const r=partRules[key];
        const result=await controls(id,source,initial,r,v=>replace(initial,r.owner.objectNumber,r.path,v),cases[key]);
        if(key==='Trapped')assert.deepEqual(result[0].entry.value,name('Unknown'));
        save('part-'+key,{rule:r,cases:result});
        console.log('PASS',id,key,result.length);
    }
}

after(() => verify('protected-parts', out));
