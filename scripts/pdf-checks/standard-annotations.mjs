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
import {installed} from '../document-check.mjs';
import {test} from 'node:test';
import assert from 'node:assert/strict';
import {engine, read, compile} from './support/runtime.mjs';
import {apply, ref, dict, obj, name, strict, candidate, exercise, patch, entries, annotations, prepare} from './support/standard-session.mjs';

const {pdfAnnotationIsVisible:visible,pdfAnnotationAppearanceValue:choose}=await engine('document/pdfAnnotationAppearanceResolver');
const {pdfAnnotationAppearancePlacement:placement}=await engine('geometry/pdfAnnotationGeometry');
const {effectivePdfVersion:version}=await installed('document/dist/pdf/document/pdfVersion.js');
const reply=replyType=>({operation:'addReplyAnnotation',pageNumber:1,parentAnnotationId:'annot:12:0',replyType,
    authorName:'Review',text:replyType==='R'?'Normal':'Grouped',x:replyType==='R'?60:100,y:95,width:18,height:18});
test('S04-004 ordinary and group relationships remain distinct',()=>{
    const raw=candidate(18);
    exercise('S04-004-group',raw,reply('Group'),(a,after)=>{
        assert.equal(a.model.header.version,'1.3');
        assert.equal(version(a.model),after?'1.6':'1.3');
        const replies=annotations(a).filter(e=>e.inReplyToRef);
        assert.deepEqual(replies.map(e=>[e.inReplyToRef,e.replyType]),after?[['12:0','Group']]:[]);
        return {version:version(a.model),replies:replies.map(e=>e.replyType)};
    });
    const input=candidate(18,(b,f)=>prepare(b,f,[reply('Group')]));
    exercise('S04-004',input,reply('R'),(a,after)=>{
        const replies=annotations(a).filter(e=>e.inReplyToRef==='12:0');
        assert.deepEqual(replies.map(e=>e.replyType),after?['Group','R']:['Group']);
        for(const r of replies){
            const item=entries(a,Number(r.ref.split(':')[0]));
            assert.deepEqual(item.IRT,ref(12));assert.equal(item.RT.value,r.replyType);
            assert.equal(r.contents,r.replyType==='R'?'Normal':'Grouped');
            assert.equal(r.missingRequiredEntries,undefined);
        }
        return replies.map(e=>[e.id,e.inReplyToRef,e.replyType,e.contents]);
    },s=>assert.throws(()=>s.apply(reply('Other')),/replyType/));
});
const close=(v,x)=>assert.ok(Math.abs(v-x)<0.0001,v+' versus '+x);
const equalPoints=(value,expected)=>{assert.equal(value.length,expected.length);value.forEach((v,i)=>close(v,expected[i]))};
const glyphs=a=>read(a,{scope:'text',page:1,lastPage:1,glyphDetails:true}).items;
test('S04-005 two independently located text quads on a rotated page',()=>{
    const input=candidate(18,(b,f)=>prepare(b,f,[{operation:'setPageGeometry',pageNumber:1,rotation:90}]));
    const words=['Confirm','Record'];
    const lines=glyphs(strict(input.bytes));
    const quadPoints=words.flatMap(word=>{
        const text=lines.find(v=>v.text.startsWith(word));
        const [x,y,,top]=text.userRect;
        const right=x+text.glyphs.slice(0,word.length).reduce((s,g)=>s+g.advance,0);
        return [x,top,right,top,x,y,right,y];
    });
    const cmd={operation:'addTextMarkupAnnotation',pageNumber:1,markupType:'Highlight',quadPoints,text:words.join(' ')};
    exercise('S04-005',input,cmd,(a,after)=>{
        assert.equal(a.model.getPages()[0].rotation,90);
        const mark=annotations(a).find(r=>r.subtype==='Highlight');
        if (!after) {assert.equal(mark,undefined);return []}
        assert.ok(Number(version(a.model))>=1.4);
        equalPoints(mark.quadPoints,quadPoints);
        const [l,b,r,t]=mark.rect;
        const ap=entries(a,Number(mark.ref.split(':')[0])).AP;
        const bounds=a.model.resolve(entries(a,ap).N).dict.entries.BBox;
        equalPoints(bounds,[0,0,r-l,t-b]);
        const matches=[];
        for(let i=0;i<2;i++){
            const [left,top,right,,,,,bottom]=mark.quadPoints.slice(i*8,i*8+8);
            assert.ok(left>=l-1e-5 && right<=r+1e-5 && bottom>=b-1e-5 && top<=t+1e-5);
            // At 90 degrees the crop-relative glyph midpoint maps back to
            // user space as (media width - y, x).
            const chars=glyphs(a).flatMap(line=>line.glyphs.flatMap(g=>{
                const x=612-(g.origin[1]+g.endPoint[1])/2,y=(g.origin[0]+g.emTop[0])/2;
                return x>left && x<right && y>bottom && y<top ? [line.text.slice(g.start,g.end)] : [];
            })).join('');
            matches.push(chars);
        }
        assert.deepEqual(matches,words);
        return {matches,rect:mark.rect.map(v=>v.toFixed(3)),quads:mark.quadPoints.map(v=>v.toFixed(3))};
    },s=>assert.throws(()=>s.apply({...cmd,quadPoints:quadPoints.slice(1)}),/quad|eight/i));
});
const flags=flags=>({operation:'setAnnotationFlags',pageNumber:1,annotationId:'annot:19:0',flags});
test('S04-006 normal, rollover and down map transformed bounds into the same rectangle',()=>{
    const phases=['N','R','D'];
    const input=candidate(74,b=>{
        const a=strict(b);
        const ap=dict(Object.fromEntries(phases.map((key,i)=>[key,dict({On:ref(100+i),Off:ref(18)})])));
        const streams=phases.map((k,i)=>obj(100+i,{kind:'stream',dict:dict({
            ...a.model.resolve(ref(18)).dict.entries,BBox:[10,20,40,80],Matrix:[0,1,-1,0,5,-7]
        }),data:Buffer.from(['1 0 0','0 1 0','0 0 1'][i]+' rg 10 20 30 60 re f\n')}));
        return compile(apply(a,{objects:[patch(a,19,{AP:ap,AS:name('On')}),...streams]}));
    });
    exercise('S04-006',input,flags(12),(a,after)=>{
        const item=a.model.resolve(ref(19));
        assert.equal(item.entries.F,after?12:4);
        const selected=phases.map((phase,i)=>{
            const target=choose(a.model.objects,item,phase);
            assert.deepEqual(target,ref(100+i));
            const {BBox,Matrix}=a.model.resolve(target).dict.entries;
            const rect=item.entries.Rect;
            const m=placement(rect,BBox,Matrix,item,a.model.getPages()[0],v=>a.model.resolve(v));
            const corners=[[10,20],[10,80],[40,20],[40,80]].map(([x,y])=>[m[0]*x+m[2]*y+m[4],m[1]*x+m[3]*y+m[5]]);
            const xs=corners.map(p=>p[0]),ys=corners.map(p=>p[1]);
            equalPoints([Math.min(...xs),Math.min(...ys),Math.max(...xs),Math.max(...ys)],rect);
            return {phase,target,m,corners};
        });
        const other=patch(a,19,{AS:name('Off')}).value;
        for(const p of phases)assert.deepEqual(choose(a.model.objects,other,p),ref(18));
        assert.equal(choose(a.model.objects,patch(a,19,{AS:name('Missing')}).value,'R'),null);
        return {selected,flags:item.entries.F};
    });
});
test('S04-007 screen and print are independent',()=>{
    const input=candidate(74);
    for(const [f,view,print] of [[36,false,true],[0,true,false],[6,false,false],[32,false,false]]){
        exercise('S04-007-'+f,input,flags(f),(a,after)=>{
            const item=a.model.resolve(ref(19));
            const screen=visible(item,'View',a.model.objects),paper=visible(item,'Print',a.model.objects);
            assert.equal(screen,after?view:true);assert.equal(paper,after?print:true);
            return {flags:item.entries.F,screen,paper};
        });
    }
});
