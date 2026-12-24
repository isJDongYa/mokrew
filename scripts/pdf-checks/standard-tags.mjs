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
import {engine, compile, read} from './support/runtime.mjs';
import {apply, ref, dict, name, obj, resolve, entries, patch, strict, candidate, exercise} from './support/standard-session.mjs';

const {extractPdfLogicalStructure:structure}=await engine('document/pdfLogicalStructure');
const {extractPdfActionRegistry:registry}=await engine('document/pdfActionRegistry');
const tagged=(elementId,alternateDescription)=>({operation:'setStructureElement',elementId,alternateDescription});

test('S04-014 preserve unknown and external continuations without executing them',()=>{
    const input=candidate(64,b=>{
        const a=strict(b);
        const action=entries(a,entries(a,1).OpenAction);
        const Next=[...action.Next,dict({S:name('XXUnresolved')}),dict({S:name('URI'),URI:'https://example.invalid/out'})];
        return compile(apply(a,{objects:[patch(a,1,{OpenAction:dict({...action,Next})})]}));
    });
    const Title='Passive links';
    exercise('S04-014',input,{operation:'setMetadata',values:{Title}},(a,after)=>{
        const row=registry(a.model).actions.find(e=>e.trigger.key==='OpenAction');
        assert.equal(row.trigger.event,'document-open');
        assert.equal(row.action.type,'GoTo');
        assert.equal(row.action.destination.pageRef,'3:0');
        assert.deepEqual(row.action.linkedActions.map(e=>e.action.type),['Named','JavaScript','XXUnresolved','URI']);
        assert.deepEqual(row.continuations.map(e=>[e.after,e.action,e.order]),
            row.action.linkedActions.map((e,index)=>[row.action.id,e.id,index+1]));
        const title=resolve(a,a.model.trailer.entries.Info)?.entries.Title;
        assert.equal(title,after?Title:undefined);
        return {row,title};
    });
});

test('S04-018 MCID scope follows the page ParentTree key on both pages',()=>{
    const alt='Berth continuation';
    exercise('S04-018',candidate(46),tagged('struct:28:0',alt),(a,after)=>{
        const s=structure(a.model);
        return [1,2].map(page=>{
            const key=entries(a,page+2).StructParents;
            assert.equal(key,page-1);
            const ids=s.parentTree.entries.find(e=>e.key===key).elementRefs;
            assert.equal(ids[0],page===1?'23:0':'28:0');
            const element=s.elements.find(e=>e.ref===ids[0]);
            const item=read(a,{scope:'text',page}).items.find(e=>e.semanticTag?.mcid===0);
            assert.equal(item.structureElementId,element.id);
            assert.equal(element.pageRef,String(page+2)+':0');
            assert.equal(element.effectiveRole.role,page===1?'H1':'P');
            assert.equal(item.text,page===1?'Berth survey':'Berth record continuation');
            assert.equal(element.alternateDescription,after && page===2 ? alt : undefined);
            return {key,ids,element,text:item.text};
        });
    });
});

test('S04-019 alternate description leaves effective and native text independently addressable',()=>{
    const alt='Two geometric letters';
    exercise('S04-019',candidate(61),tagged('struct:19:0',alt),(a,after)=>{
        const element=structure(a.model).elements.find(e=>e.ref==='19:0');
        assert.equal(element.alternateDescription,after?alt:undefined);
        const text=read(a,{scope:'text',page:1}).items;
        const rows=text.filter(i=>i.structureElementId===element.id);
        assert.equal(rows.length,1);
        const {nativeText,actualText,text:effective}=rows[0];
        assert.equal(nativeText,'BA');
        assert.equal(actualText,'Structure-tree replacement');
        assert.equal(effective,actualText);assert.equal(element.actualText,actualText);
        assert.equal(text.filter(i=>i.text===alt).length,0);
        assert.equal(read(a,{scope:'search',query:actualText}).items.length,1);
        return {element,nativeText,effective};
    });
});

test('S04-020 a merged cell occupies two rows and two columns, explicit headers point to the right column',()=>{
    const input=candidate(51,b=>{
        const a=strict(b);
        const attrs=fields=>dict({O:name('Table'),...fields});
        const stream=resolve(a,ref(6));
        const data=Buffer.from(stream.data.toString('latin1').replace(
            'BT /F1 12 Tf 42 105 Td (Unassigned structure text) Tj ET',
            '/TD << /MCID 5 >> BDC\nBT /F1 11 Tf 164 105 Td (990 kg) Tj ET\nEMC'),'latin1');
        const [k,nodes,...rest]=entries(a,19).Nums;
        return compile(apply(a,{objects:[
            obj(6,{kind:'stream',dict:dict({Length:data.length}),data}),
            patch(a,19,{Nums:[k,[...nodes,ref(41)],...rest]}),
            patch(a,11,{K:[ref(12),ref(13),ref(40)]}),
            patch(a,14,{A:attrs({Scope:name('Column'),ColSpan:2})}),
            patch(a,16,{A:attrs({ColSpan:2,RowSpan:2})}),
            obj(40,dict({Type:name('StructElem'),S:name('TR'),P:ref(11),K:[ref(41)]})),
            obj(41,dict({Type:name('StructElem'),S:name('TD'),P:ref(40),Pg:ref(3),K:5}))
        ]}));
    });
    const command={operation:'setStructureTableHeaders',elementId:'struct:17:0',headerIds:['struct:15:0']};
    exercise('S04-020',input,command,(a,after)=>{
        const cells=read(a,{scope:'tables'}).items.map(({text,rowIndex,columnIndex,rowSpan,columnSpan,headers,headerSource})=>
            [text,rowIndex,columnIndex,rowSpan,columnSpan,headers,headerSource]);
        assert.deepEqual(cells,[
            ['Batch',1,1,1,2,[],'position'],['Recorded mass',1,3,1,1,[],'position'],
            ['Berth 12',2,1,2,2,['struct:14:0'],'position'],
            ['940 kg',2,3,1,1,[after?'struct:15:0':'struct:14:0'],'Headers'],
            ['990 kg',3,3,1,1,['struct:15:0'],'position']
        ]);
        if(after)assert.ok(entries(a,15).ID);
        return {cells,headerKey:entries(a,15).ID};
    },s=>assert.throws(()=>s.apply({...command,headerIds:['struct:16:0']}),/header/iu));
});
