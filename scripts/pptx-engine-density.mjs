import assert from 'node:assert/strict';
import { serialize } from 'node:v8';
import { readFileSync,writeFileSync } from 'node:fs';

export function profileEdits({id,stem,row,source,sha,open,close,measure,archive}){
  if(id.startsWith('B')){
    const doc=measure('open',()=>open(id+'.pptx',source));
    try {
      const parts=archive(source),slides=doc.ast().presentation.slides;
      const expected=new Map();
      const selected=[0,Math.floor(slides.length/2),slides.length-1];
      assert.equal(slides.length,Number(id.slice(1)));
      row.dense=[];
      for(const [idx,index] of [...selected,null].entries()){
        const s=slides[index];
        const command=index===null?{kind:'presentation.replacePresentationFonts',from:'Arial',to:'Georgia'}:
          {kind:'presentation.setSlideHidden',slideId:s.id,hidden:!s.hidden};
        if(s) expected.set(s.id,!s.hidden);
        const phase='step'+(idx+1);
        const apply=measure(phase+'.apply',()=>doc.apply(command,{baseRevision:doc.state().revision}));
        assert.ok(apply.changed);
        const revision=doc.state().revision;
        const written=measure(phase+'.compile',()=>doc.serialize({archiveMode:'incremental'}));
        assert.equal(doc.lastCompilation().revision,revision);
        const path=stem+'-'+phase+'.pptx';
        measure(phase+'.disk',()=>writeFileSync(path,written,{flag:'wx',flush:true}));
        doc.acceptSaved(revision);
        assert.equal(doc.state().dirty,false);
        const bytes=readFileSync(path);
        assert.ok(bytes.equals(written));
        const after=archive(bytes);
        assert.deepEqual([...after.keys()].sort(),[...parts.keys()].sort());
        const changed=[...after.keys()].filter(k=>Buffer.compare(after.get(k),parts.get(k))!==0).sort();
        const touched=changed.reduce((total,k)=>total+after.get(k).length,0);
        assert.deepEqual(changed,[...doc.lastCompilation().changedParts].sort());
        if(s)assert.deepEqual(changed,slides.filter(x=>expected.has(x.id)).map(x=>x.partPath).sort());
        else assert.ok(slides.every(x=>changed.includes(x.partPath)));
        assert.ok(!changed.some(x=>x.endsWith('.rels')||x.startsWith('ppt/media/')));
        const reopened=measure(phase+'.reopen',()=>open(path,bytes));
        try {
          const deck=reopened.ast().presentation;
          assert.equal(deck.slides.length,slides.length);
          const affected=[];
          for(const [pos,slide] of deck.slides.entries()){
            assert.equal(slide.id,slides[pos].id);
            assert.equal(!!slide.hidden,expected.get(slide.id)??!!slides[pos].hidden);
            const faces=reopened.ast().typefacesByPart[slide.partPath];
            if(!s){assert.ok(faces.includes('Georgia')&&!faces.includes('Arial'));affected.push(slide.id);}
            else assert.ok(faces.includes('Arial'));
          }
          row.dense.push({command,revision,touched,changed,affected:s?[...expected.keys()]:affected,
            output:bytes.length,sha256:sha(bytes),parts:parts.size,amplification:bytes.length/touched,
            reused:doc.lastCompilation().reusedCount});
        }finally{close(reopened);}
      }
    }finally{close(doc);}
    return;
  }

  row.history=[];
  for(const count of [1,20]){
    const doc=open(id+'.pptx',source);
    try {
      const initial=doc.ast(),eligible=x=>x.type==='shape'&&!x.locks?.noSelect;
      const s=initial.presentation.slides.find(slide=>slide.elements.some(eligible)),target=s.elements.find(eligible);
      const snapshots=[initial];
      const run=(phase,fn)=>measure(count+'.'+phase,fn);
      global.gc();
      const start=process.memoryUsage();
      for(let i=1;i<=count;i++){
        const receipt=run('commit.'+i,()=>doc.apply({kind:'presentation.setShapeName',slideId:s.id,shapeId:target.id,name:'History '+i}));
        assert.ok(receipt.changed);
        snapshots.push(doc.ast());
      }
      global.gc();
      const end=process.memoryUsage();
      const retained=doc.retainedState();
      assert.equal(retained.history,count);
      const latest=doc.ast();
      assert.equal(latest.presentation.slides.find(slide=>slide.id===s.id).elements.find(x=>x.id===target.id).name,'History '+count);
      assert.ok(run('undo',()=>doc.undo()));assert.strictEqual(doc.ast(),snapshots[count-1]);
      assert.ok(run('redo',()=>doc.redo()));assert.strictEqual(doc.ast(),latest);
      run('undoAll',()=>{
        for(let i=count-1;i>=0;i--){assert.ok(doc.undo());assert.strictEqual(doc.ast(),snapshots[i]);}
      });
      assert.equal(doc.state().dirty,false);
      assert.strictEqual(doc.ast(),initial);
      assert.equal(sha(doc.serialize()),row.sha256);
      const snapshotDelta=serialize(snapshots).length-serialize([initial]).length;
      row.history.push({slideId:s.id,shapeId:target.id,count,retained,start,end,heapDelta:end.heapUsed-start.heapUsed,snapshotDelta});
      snapshots.length=0;
    }finally{close(doc);}
  }
}

export function profileMedia({id,stem,row,source,sha,open,close,measure,archive}){
  const doc=measure('mediaOpen',()=>open(id+'.pptx',source));
  try {
    const ast=doc.ast();
    const files=ast.source.resources;
    const readResource=(session,part,phase)=>{
      const asset=measure(phase+'.'+part,()=>session.readPreviewResource(part));
      assert.ok(asset.bytes.length);
      return {bytes:asset.bytes.length,sha256:sha(asset.bytes),mimeType:asset.mimeType};
    };
    row.resources=[];
    for(const {partPath,bytes,decode} of files){
      const cold=readResource(doc,partPath,'first');
      const hot=readResource(doc,partPath,'repeat');
      assert.deepEqual(hot,cold);
      row.resources.push({partPath,bytes,decode,cold});
    }
    assert.ok(files.length);
    const first=ast.presentation.slides[0];
    const video=first.elements.find(e=>e.type==='video');
    if(!['P101','P123'].includes(id))return;
    const bounds={...video.bounds,x:video.bounds.x+12700};
    const target=id==='P101'?{kind:'presentation.setShapeTransform',slideId:first.id,shapeId:video.id,bounds}:
      {kind:'presentation.setSlideTransition',slideId:first.id,transition:{advanceAfterMs:4300},patch:true};
    row.command=target;
    const result=measure('commit',()=>doc.apply(target,{baseRevision:0}));
    assert.ok(result.changed);
    const after=doc.ast();
    assert.ok(doc.undo());assert.strictEqual(doc.ast(),ast);
    assert.ok(doc.redo());assert.strictEqual(doc.ast(),after);
    const revision=doc.state().revision;
    const bytes=measure('serialize',()=>doc.serialize({archiveMode:'incremental'}));
    const path=stem+'-playback.pptx';
    measure('publish',()=>writeFileSync(path,bytes,{flag:'wx',flush:true}));
    doc.acceptSaved(revision);
    const disk=readFileSync(path);
    assert.ok(Buffer.from(bytes).equals(disk));
    const cold=measure('reopen',()=>open(path,disk));
    try {
      for(const s of [doc,cold]){
        const slide=s.ast().presentation.slides[0];
        const moved=slide.elements.find(x=>x.id===video.id);
        assert.deepEqual(moved.bounds,id==='P101'?bounds:video.bounds);
        assert.equal(slide.transition?.advanceAfterMs,id==='P123'?4300:first.transition?.advanceAfterMs);
      }
      const before=archive(source),out=archive(disk);
      const hashes=parts=>[...parts].filter(([key])=>key.startsWith('ppt/media/')).map(([k,b])=>[k,b.length,sha(b)]).sort();
      assert.deepEqual(hashes(before),hashes(out));
      assert.deepEqual([...before.keys()].sort(),[...out.keys()].sort());
      const changed=[...before.keys()].filter(k=>Buffer.compare(before.get(k),out.get(k))!==0);
      assert.deepEqual(changed,[first.partPath]);
      row.saved={bytes:disk.length,sha256:sha(disk),changed,media:hashes(out),replacedMediaBytes:0,compiled:doc.lastCompilation()};
      for(const asset of row.resources)assert.deepEqual(readResource(cold,asset.partPath,'reopen'),asset.cold);
    } finally {close(cold);}
  } finally {measure('close',()=>close(doc));}
}
