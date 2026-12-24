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
import {readFileSync, writeFileSync, existsSync} from 'node:fs';
import {join} from 'node:path';
import {compile, read, engine, out, sha} from './support/runtime.mjs';
import {apply, ref, dict, name, obj, resolve, entries, patch, strict, candidate, exercise, prepare} from './support/standard-session.mjs';

const {readPdfAstContentStream:ops}=await engine('document/pdfDocumentAst');
const {decodePdfStreamData:decode}=await engine('filters/pdfFilters');
const set=(fieldName,value,selectedIndexes)=>({operation:'setFormFieldValue',fieldName,value,...(selectedIndexes?{selectedIndexes}:{})});
const fields=a=>read(a,{scope:'fields',limit:100}).items;
const field=(a,name)=>fields(a).find(f=>f.name===name);
const number=v=>Number(v.ref.split(':')[0]);
const change=(b,builder)=>{const a=strict(b);return compile(apply(a,{objects:builder(a)}))};
const appearance=(a,id)=>{
    const ap=entries(a,entries(a,id).AP);
    return ops(a,ap.N).nodes.filter(n=>n.operator==='Tj').map(n=>n.operands[0]).join('\n');
};
const without=(e,...keys)=>Object.fromEntries(Object.entries(e).filter(([k])=>!keys.includes(k)));
const choices=[['P','First priority'],['P','Second priority'],['F','Follow up']];
const duplicate=candidate(14,b=>change(b,a=>[patch(a,15,{Opt:choices,I:[0]})]));
const mounted=prepare(duplicate.bytes,duplicate.file,[set('status','P',[0])]);
{
    const f=join(out,'pdf-duplicate-choice-'+sha(mounted).slice(0,14)+'.pdf');
    if (!existsSync(f)) writeFileSync(f,mounted,{flag:'wx'});
    assert.equal(sha(readFileSync(f)),sha(mounted));
    console.log('choice fixture',f);
}
test('S04-009 a logical field has two widgets on different pages',()=>{
    const input=candidate(14,b=>change(b,a=>{
        const widget=entries(a,30);
        const page=entries(a,7);
        const child=without(widget,'DV','T','V','AA');
        return [patch(a,7,{Annots:[...page.Annots,ref(81)]}),
            obj(30,dict({...without(widget,'AP','MK','F','Rect','BS','Type','Subtype'),Kids:[ref(81),ref(82)]})),
            obj(81,dict({...child,Parent:ref(30),P:ref(7),Rect:[48,160,325,246]})),
            obj(82,dict({...child,Parent:ref(30),P:ref(29)})),
            patch(a,29,{Annots:entries(a,29).Annots.map(r=>r.objectNumber===30?ref(82):r)})];
    }));
    exercise('S04-009',input,set('inspection.memo','A2'),(a,after)=>{
        const f=field(a,'inspection.memo');
        const reverse=[];
        const value=after?'A2':'Bay 07\nOK';
        assert.equal(f.value,value);
        assert.equal(f.widgets.length,2);
        for (const p of a.model.getPages()) {
            for(const r of resolve(a,p.dict.entries.Annots)){
                const w=entries(a,r);
                if (w.Parent?.objectNumber!==30) continue;
                assert.deepEqual(w.P,p.pageRef);
                const leaf=entries(a,w.Parent);
                const fullName=entries(a,leaf.Parent).T+'.'+leaf.T;
                assert.equal(fullName,f.name);
                const current=resolve(a,leaf.V);
                assert.equal(current.kind==='stream'?decode(current.data,current.dict).toString('latin1'):current,value);
                reverse.push({page:p.pageNumber,id:r.objectNumber,fullName,value});
                if(after)assert.match(appearance(a,r),/A2|4132/);
            }
        }
        assert.deepEqual(reverse.map(v=>v.page),[1,2]);
        assert.deepEqual(f.widgets.map(w=>[number(w),w.pageNumber]),reverse.map(v=>[v.id,v.page]));
        return {value,reverse};
    });
});
test('S04-010 ancestors supply appearance and constraints independently of sibling overrides',()=>{
    const input=candidate(14,b=>change(b,a=>[
        patch(a,41,{Kids:[ref(30),ref(81)],TU:'Ancestor',TM:'External',DV:'Start'}),
        obj(81,dict({T:'second',Parent:ref(41),V:'OK',Ff:0,DA:'/Helv 8 Tf 0 g',MaxLen:2})),
    ]));
    exercise('S04-010',input,set('inspection.second','AB'),(a,after)=>{
        const first=field(a,'inspection.memo'),second=field(a,'inspection.second');
        assert.equal(first.type,'Tx');assert.equal(second.type,'Tx');
        assert.equal(first.flags,4098);assert.equal(second.flags,0);
        assert.equal(first.maxLength,12);assert.equal(second.maxLength,2);
        assert.equal(first.defaultAppearance,'/Helv 10 Tf 0 g');
        assert.equal(second.defaultAppearance,'/Helv 8 Tf 0 g');
        assert.equal(first.defaultValue,'Bay 07 OK');assert.equal(second.defaultValue,'Start');
        assert.equal(second.value,after?'AB':'OK');
        for (const f of [first,second]) {
            assert.equal(f.alternateName,undefined);assert.equal(f.mappingName,undefined);
        }
        return {values:[first,second].map(({type,name,flags,maxLength,defaultAppearance,value,defaultValue})=>
            ({type,name,flags,maxLength,defaultAppearance,value,defaultValue}))};
    },s=>assert.throws(()=>s.apply(set('inspection.second','ABC')),/MaxLen/));
});
test('S04-011 custom checkbox on-state maps to all three appearances',()=>{
    const input=candidate(3,b=>change(b,a=>{
        const states=entries(a,14).AP.entries;
        const AP=dict(Object.fromEntries(['N','R','D'].map(k=>{
            const {Off,Yes}=states[k].entries;
            return [k,dict({Off,Approved:Yes})];
        })));
        return [patch(a,14,{AP,V:name('Approved'),AS:name('Approved'),Ff:0})];
    }));
    const check=(a,on)=>{
        const e=entries(a,14),v=on?'Approved':'Off';
        assert.equal(field(a,'reviewed').value,v);
        assert.equal(e.V.value,v);assert.equal(e.AS.value,v);
        const selected=['N','R','D'].map(k=>{
            const states=entries(a,e.AP.entries[k]);
            assert.deepEqual(Object.keys(states).sort(),['Approved','Off']);
            assert.equal(resolve(a,states[v]).kind,'stream');
            return states[v];
        });
        return {v,selected};
    };
    exercise('S04-011',input,set('reviewed','Off'),(a,changed)=>check(a,!changed),
        s=>assert.throws(()=>s.apply(set('reviewed','Yes')),/appearance|state|available|valid/i));
    exercise('S04-011-on',{...input,bytes:readFileSync(join(out,'S04-011-out.pdf'))},set('reviewed','Approved'),check);
});
test('S04-012 duplicate exports preserve the actual label, including multi-select',()=>{
    exercise('S04-012',{...duplicate,bytes:mounted},set('status','P',[1]),(a,after)=>{
        const f=field(a,'status'),index=after?1:0;
        assert.equal(f.value,'P');
        assert.deepEqual(f.selectedIndexes,[index]);assert.deepEqual(entries(a,15).I,[index]);
        const visible=f.options[index].displayValue;
        assert.equal(visible,choices[index][1]);
        const ap=appearance(a,15);
        assert.ok(ap.includes(visible) || ap.includes(Buffer.from(visible).toString('hex').toUpperCase()),ap.slice(-400));
        return {value:f.value,index,visible,appearance:sha(ap)};
    },s=>{
        for(const ids of [[2],[-1],[0,1],[0.1],[]])assert.throws(()=>s.apply(set('status','P',ids)),/indexes/);
        assert.throws(()=>s.apply(set('station','X',[0])),/indexes/);
    });
    const multi=candidate(17,b=>change(b,a=>[patch(a,51,{V:['P'],I:[0],Opt:choices})]));
    exercise('S04-012-multi',multi,set('labels',['P','P'],[0,1]),(a,after)=>{
        const f=field(a,'labels');
        assert.deepEqual(f.selectedIndexes,after?[0,1]:[0]);
        assert.deepEqual(f.value,after?['P','P']:['P']);
        return {values:f.value,indices:f.selectedIndexes};
    },s=>{
        for(const ids of [[1,0],[0,0],[0,2]])assert.throws(()=>s.apply(set('labels',['P','P'],ids)),/indexes/);
    });
});
test('S04-013 flatten only the selected field, keeping others writable',()=>{
    const input=candidate(17);
    const before=strict(input.bytes),target=field(before,'destination');
    const id=number(target),source=entries(before,id).AP.entries.N;
    exercise('S04-013',input,{operation:'flattenFields',fieldIds:[target.id]},(a,after)=>{
        const p=a.model.getPages()[0];
        const live=fields(a).map(f=>f.name);
        const annots=resolve(a,p.dict.entries.Annots).map(r=>r.objectNumber);
        assert.equal(live.includes('destination'),!after);
        if(!after) assert.deepEqual(a.model.objectReferences.incoming.get(id+' 0').map(v=>v.path[0]).sort(),['Annots','Fields']);
        assert.equal(annots.includes(id),!after);
        assert.ok(live.includes('manifest'));
        const resources=entries(a,p.resources);
        const x=resources.XObject ? entries(a,resources.XObject) : {};
        const appearanceKey=Object.keys(x).find(k=>x[k]?.objectNumber===source.objectNumber);
        if(after){
            assert.ok(appearanceKey);
            const contents=p.dict.entries.Contents;
            const refs=Array.isArray(resolve(a,contents))?resolve(a,contents):[contents];
            assert.ok(refs.some(v=>ops(a,v).nodes.some(n=>n.operator==='Do' && n.operands[0]?.value===appearanceKey)));
            assert.equal(a.model.objectReferences.incoming.has(id+' 0'),false);
        }
        return {live,annots,appearanceKey};
    });
    const result=prepare(readFileSync(join(out,'S04-013-out.pdf')),input.file,[set('manifest','WORKS')]);
    assert.equal(field(strict(result),'manifest').value,'WORKS');
    writeFileSync(join(out,'S04-013-edit-again.pdf'),result);
});
