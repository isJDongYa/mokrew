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
import assert from 'node:assert/strict';
import test from 'node:test';
import {readFileSync, writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {setup, sample, save, sha} from './support/runtime.mjs';
import {fixture} from './support/commands.mjs';

const restriction='pdf-34-calibration-packet-protection.pdf';
const variants=[
    ['014','layers',97,12,{}],
    ['017','paragraphs',88,88,{page:1,lastPage:2}],
    ['018','tables',51,51,{page:1}],
];
test('PDF-KQ-014/017/018 authorized scope cursors identify one document and revision',()=>setup(async ctx=>{
    const path=join(ctx.project,'restricted.pdf');
    writeFileSync(path,sample(restriction));
    const protectedDoc=await ctx.send('document.open',{path,editor:true,password:'synthetic-reader-34'});
    for(const [code,scope,n,extra,options] of variants){
        const name=fixture(n);
        const {id,path:source}=await ctx.open(name);
        const read=async doc=>{
            const whole=await ctx.query(doc,scope,{...options,limit:100});
            assert.ok(whole.items.length>0&&whole.documentId&&whole.snapshot);
            const pages=[],items=[];
            let cursor;
            do {
                const page=await ctx.query(doc,scope,{...options,limit:1,...(cursor?{cursor}:{})});
                assert.equal(page.documentId,whole.documentId);
                assert.equal(page.revision,whole.revision);
                assert.equal(page.snapshot,whole.snapshot);
                assert.equal(page.offset,items.length);
                assert.ok(page.items.length<=1);
                items.push(...page.items);
                cursor=page.nextCursor;
                if(cursor)assert.ok(page.items.length&&items.length<=whole.items.length);
                pages.push({offset:page.offset,next:cursor});
            }while(cursor);
            assert.deepEqual(items,whole.items);
            return {items,pages,snapshot:whole.snapshot,revision:whole.revision,documentId:whole.documentId};
        };
        const data=await read(id);
        await assert.rejects(ctx.query(protectedDoc.id,scope,options),/权限|复制|授权|禁止/u);
        if(scope==='layers'){
            const [group]=data.items;
            assert.deepEqual(group.intents,['View','Design']);
            assert.ok(group.visible&&!group.printable&&!group.locked);
            const request={page:1,query:'Technical viewing plate'};
            const show=()=>ctx.query(id,'search',request);
            assert.equal((await show()).items.length,1);
            const hidden=await ctx.query(id,'text',{page:1,layerVisibility:{[group.id]:false}});
            assert.ok(!hidden.items.some(i=>i.text===request.query));
            await assert.rejects(ctx.query(id,'search',{...request,layerVisibility:{[group.id]:false}}),/图层/u);
            const all=await ctx.query(id,'text',{page:1,layerMode:'all',layerVisibility:{[group.id]:false}});
            const plate=all.items.find(i=>i.text===request.query);
            assert.equal(plate.layerProjection.visible,false);
            assert.equal(plate.layerProjection.visibleByDefault,true);
            assert.equal((await show()).items.length,1);
            assert.deepEqual(await read(id),data);
            data.temporary=plate.layerProjection;
        }else if(scope==='paragraphs'){
            assert.deepEqual(data.items.map(v=>v.confidence),[...Array(5).fill('authored'),'inferred','inferred']);
            for(const p of data.items){
                assert.equal(p.evidence,p.page===1?'structure':'geometry');
                assert.ok(p.parts.length>0);
                for(const part of p.parts) {
                    const sources=part.nativeSources??[part];
                    assert.ok(sources.length);
                    if(part.nativeSources)assert.ok(part.readOnly&&!part.editTarget);
                    for(const {selection,origin} of sources) {
                        assert.equal(selection.documentId,data.documentId);
                        assert.equal(selection.revision,data.revision);
                        assert.ok(selection.nodeId&&origin.streamReference);
                        assert.ok((await ctx.query(id,'node',{nodeId:selection.nodeId})).node);
                    }
                    assert.equal(p.text.slice(part.groupStart,part.groupEnd),part.text);
                }
            }
        }else{
            const cells=data.items;
            assert.deepEqual(cells.map(v=>[v.rowIndex,v.columnIndex,v.rowSpan,v.columnSpan]),
                [[1,1,1,1],[1,2,1,1],[2,1,1,1],[2,2,1,1]]);
            assert.equal(cells[3].text,'940 kg');
            assert.equal(cells[3].headerSource,'Headers');
            assert.deepEqual(cells[3].headers,[cells[0].id]);
            for(const c of cells){
                assert.ok(c.parts.length);
                const part=c.parts[0],row=await ctx.query(id,'node',{nodeId:part.selection.nodeId});
                assert.equal(row.revision,data.revision);
                assert.ok(part.origin?.streamReference&&row.node);
            }
        }
        const peer=extra===n?id:(await ctx.open(fixture(extra))).id;
        const pages=extra===n?data:await read(peer);
        const cursor=pages.pages[0].next;
        assert.ok(cursor);
        const twin=join(ctx.project,'other-'+name);
        writeFileSync(twin,sample(fixture(extra)));
        const next=await ctx.send('document.open',{path:twin,editor:true});
        const stale=k=>ctx.query(k,scope,{...options,limit:1,cursor});
        await assert.rejects(stale(next.id),/游标|快照/u);
        const before=await ctx.send('document.status',{id:peer});
        await ctx.send('document.pdfEdit',{id:peer,revision:before.revision,
            edit:{operation:'setMetadata',values:{Title:'Pagination '+code}}});
        await assert.rejects(stale(peer),/游标|快照/u);
        await ctx.send('document.command',{id:peer,direction:'undo'});
        await assert.rejects(stale(peer),/游标|快照/u);
        assert.deepEqual(readFileSync(source),sample(name));
        save('KQ-'+code,{scope,name,original:sha(sample(name)),data,pagination:extra===n?undefined:pages,
            foreignRejected:true,protectedRejected:true,expiredRejected:true,undoRejected:true});
    }
}));
