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
import {engine, compile} from './support/runtime.mjs';
import {apply, open, ref, dict, name, obj, resolve, entries, patch, strict, marks, annotations, candidate, exercise, prepare} from './support/standard-session.mjs';

const {collectPdfNamedDestinationContexts:destinations}=await engine('document/pdfDestinationStructure');
const {collectPdfNamedDestinationReferences:references}=await engine('editing/pdfNamedDestinationEditing');
const add=(title,parentOutlineId)=>({operation:'addOutlineItem',title,pageNumber:2,parentOutlineId});
test('S04-001 XYZ keeps omitted values distinct from zero',()=>{
    const input=candidate(50,(b,f)=>prepare(b,f,[{...add('Jump'),view:{x:32,y:90,zoom:1.25}}]));
    const outlineId=marks(strict(input.bytes))[0].id;
    const cmd={operation:'updateOutlineItem',outlineId,pageNumber:2,view:{x:0,y:187,zoom:null}};
    const check=(a,view)=>{
        const [v]=marks(a);
        assert.deepEqual(v.parameters,view);
        assert.equal(v.pageNumber,2);
        assert.equal(v.pageRef,'4:0');
        assert.equal(v.fit,'XYZ');
        const {Dest}=entries(a,Number(v.ref.split(':')[0]));
        assert.deepEqual(Dest,[ref(4),name('XYZ'),...view]);
        return Dest;
    };
    exercise('S04-001',input,cmd,(a,changed)=>check(a,changed?[0,187,null]:[32,90,1.25]),s=>{
        const before=s.ast();
        assert.throws(()=>s.apply({...cmd,view:{x:0,y:100,zoom:-1}}),/zoom/);
        assert.equal(s.ast(),before);
    });
    exercise('S04-001-null',input,{...cmd,view:{x:null,y:null,zoom:2}},(a,changed)=>check(a,changed?[null,null,2]:[32,90,1.25]));
});
test('S04-002 rename local destinations through references without editing remote targets',()=>{
    const input=candidate(50,(b,f)=>{
        const a=strict(prepare(b,f,[{operation:'addNamedDestination',name:'Old',pageNumber:3,fit:'XYZ',parameters:[null,187,null]},add('Jump')]));
        const mark=Number(marks(a)[0].ref.split(':')[0]);
        const link=(n,more)=>obj(n,dict({Type:name('Annot'),Subtype:name('Link'),P:ref(3),Rect:[30,100+(n-30)*30,150,119+(n-30)*30],...more}));
        return compile(apply(a,{objects:[
            patch(a,3,{Annots:[ref(11),ref(30),ref(31),ref(32)]}),patch(a,mark,{Dest:'Old'}),
            link(30,{Dest:ref(33)}),link(31,{A:ref(34)}),link(32,{A:dict({S:name('GoToR'),F:'other.pdf',D:ref(33)})}),
            obj(33,'Old'),obj(34,dict({S:name('GoTo'),D:ref(33)}))
        ]}));
    });
    exercise('S04-002',input,{operation:'updateNamedDestination',destinationName:'Old',name:'New'},(a,changed)=>{
        const target=changed?'New':'Old';
        const [dest]=destinations(a.model);
        assert.equal(dest.name,target);
        assert.equal(dest.pageNumber,3);
        assert.deepEqual(dest.parameters,[null,187,null]);
        assert.equal(references(a.model,target).length,3);
        assert.equal(references(a.model,changed?'Old':'New').length,0);
        const [bookmark]=marks(a);
        assert.equal(bookmark.destinationName,target);
        assert.equal(bookmark.pageNumber,3);
        assert.equal(resolve(a,entries(a,30).Dest),target);
        assert.equal(resolve(a,entries(a,34).D),target);
        assert.equal(resolve(a,entries(a,32).A.entries.D),'Old');
        const links=annotations(a).filter(x=>x.ref==='30:0'||x.ref==='31:0');
        assert.equal(links.length,2);
        for (const link of links) {
            const location=link.destination??link.action.destination;
            assert.equal(location.destinationName,target);
            assert.equal(location.pageNumber,3);
        }
        return {target,links,remote:entries(a,32).A,refs:references(a.model,target).sort(),destination:dest.entryValue};
    },s=>assert.throws(()=>s.apply({operation:'deleteNamedDestination',destinationName:'Old'}),/referenced/));
});
test('S04-003 signed counts reflect only visible descendants of expanded children',()=>{
    const input=candidate(9,(b,f)=>{
        const s=open(f,b);
        try {
            const top=marks(s.ast())[0].id;
            s.apply(add('Alpha',top));
            const child=marks(s.ast())[0].items[0].id;
            s.apply(add('Beta',top));
            s.apply(add('Leaf',child));
            s.apply({operation:'setOutlineItemOpen',outlineId:child,open:false});
            return s.serialize();
        } finally {s.close();}
    });
    exercise('S04-003',input,{operation:'setOutlineItemOpen',outlineId:'outline:20:0',open:false},(a,changed)=>{
        const root=entries(a,a.model.catalog.entries.Outlines);
        const parent=entries(a,20);
        assert.deepEqual(root.First,ref(20));assert.deepEqual(root.Last,ref(20));
        assert.equal(root.Count,changed?1:3);
        assert.equal(parent.Count,changed?-2:2);
        const left=entries(a,parent.First),right=entries(a,parent.Last);
        assert.deepEqual(left.Parent,ref(20));assert.deepEqual(right.Parent,ref(20));
        assert.deepEqual(left.Next,parent.Last);assert.deepEqual(right.Prev,parent.First);
        assert.equal(left.Prev,undefined);assert.equal(right.Next,undefined);
        assert.equal(left.Count,-1);
        assert.deepEqual(left.First,left.Last);
        assert.deepEqual(entries(a,left.First).Parent,parent.First);
        return {root,parent,left,right};
    });
});
