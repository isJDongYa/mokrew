import {test} from 'node:test';
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {execFileSync} from 'node:child_process';
import {createCanvas,loadImage} from '@napi-rs/canvas';
import {pdfClusterVariant} from './pdf-cluster-fixture.mjs';
import {parse,read,setup,sample,save,out,sha} from './pdf-core-runtime.mjs';
import {raster,environmentBonds} from './pdf-core-raster.mjs';

const base='pdf-60-native-cid-vertical-and-cff-fonts.pdf';
const combining='pdf-core-mokrew-k082-conflict-20261214-6f4d.pdf';
const {readOfficeSelection}=await import(pathToFileURL(resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree',
  'node_modules/@mokrew/growth.documents/dist/reference-selection.js')));

const variant=options=>pdfClusterVariant(sample(base),options);

function copy(ctx,id,selection,start,end,legacy=false){
  const anchor={format:'pdf',page:1,excerpt:'CLIENT TEXT'};
  if(legacy){
    anchor.targets=[{type:'text',address:selection}];
    anchor.text={start,end};
  }else anchor.targets=[
    {type:'text-anchor',address:{...selection,offset:start}},{type:'text-focus',address:{...selection,offset:end}},
  ];
  return readOfficeSelection(async request=>(await ctx.send('document.preview',{id,...request})).content,anchor,true);
}

test('PDF-S03-013/014 PDF-K-I-001/005 whole-glyph references preserve literal substring results and original bytes',()=>setup(async ctx=>{
  const input=variant({ligature:true}),path=join(ctx.project,'ligature.pdf');
  writeFileSync(path,input);
  const {id}=await ctx.send('document.open',{path,editor:true});
  await ctx.send('document.mode',{id,edit:true});
  const inspect=async document=>{
    const rows=(await ctx.query(document,'text',{page:1,glyphDetails:true})).items;
    const row=rows.find(r=>r.text==='Ωffi🚀');
    assert.ok(row && row.readOnly && row.reason==='ligature');
    assert.deepEqual(row.sourceCodes.map(c=>[c.hex,c.code,c.cid,c.gid,c.unicode,c.mapping]),[
      ['41',65,100,3,'Ω','ToUnicode'],['8101',33025,101,2,'ffi','ToUnicode'],['8102',33026,102,3,'🚀','ToUnicode']]);
    assert.deepEqual(row.clusters.map(c=>[c.start,c.end,c.glyphStart,c.glyphEnd,c.byteStart,c.byteEnd]),
      [[0,1,0,1,0,1],[1,4,1,2,1,3],[4,6,2,3,3,5]]);
    const results=[];
    for(const [query,from,to,full] of [['ffi',1,4,'ffi'],['fi',2,4,'ffi'],['i🚀',3,6,'ffi🚀']]){
      const hits=await ctx.query(document,'search',{page:1,query});
      const part=hits.items[0].parts[0],{selection}=part;
      assert.deepEqual([part.start,part.end,part.text],[from,to,query]);
      assert.deepEqual([selection.start,selection.end],[1,to]);
      assert.equal(selection.nodeId,row.astSelection.nodeId);
      assert.deepEqual(part.rect,[54,250,to===4?84:106,290]);
      if(from!==1) {
        assert.equal(part.selectionAdjusted,true);
        assert.equal(part.selectionText,full);
      } else assert.equal(part.selectionAdjusted,undefined);
      for(const [start,end,legacy] of [[1,to,false],[to,1,false],[1,to,true]])
        assert.equal(await copy(ctx,document,selection,start,end,legacy),full);
      results.push(part);
    }
    const sel=results[0].selection;
    for(const legacy of [true,false])for(const [a,b] of [[2,4],[1,3],[4,5],[5,6],[-1,6],[1,9]])
      await assert.rejects(copy(ctx,document,sel,a,b,legacy),/失效/u);
    return {row,results};
  };
  const before=await inspect(id);
  const state=await ctx.send('document.status',{id});
  await ctx.tool('document_edit',{id,revision:state.revision,edit:{operation:'setMetadata',values:{Title:'Cluster'}}});
  await assert.rejects(copy(ctx,id,before.row.astSelection,1,4),/失效/u);
  await ctx.send('document.command',{id,direction:'undo'});
  await ctx.send('document.command',{id,direction:'redo'});
  assert.deepEqual(readFileSync(path),input);
  await ctx.send('document.save',{id});
  await ctx.send('document.discard',{id});
  const updated=readFileSync(path);
  assert.deepEqual(updated.subarray(0,input.length),input);
  const reopened=await inspect((await ctx.send('document.open',{path,editor:true})).id);
  assert.deepEqual(reopened.row.sourceCodes,before.row.sourceCodes);
  const other=await ctx.open(combining);
  const accent=(await ctx.query(other.id,'search',{page:1,query:'e'})).items[0].parts[0];
  assert.equal(accent.text,'e');
  assert.equal(accent.selectionText,'e\u0301');
  assert.deepEqual([accent.selection.start,accent.selection.end],[2,4]);
  for(const legacy of [true,false]){
    assert.equal(await copy(ctx,other.id,accent.selection,2,4,legacy),'e\u0301');
    await assert.rejects(copy(ctx,other.id,accent.selection,2,3,legacy),/失效/u);
  }
  const saved=join(out,'ligature.pdf');
  writeFileSync(saved,updated);
  const independent=JSON.parse(execFileSync(process.env.MOKREW_PDF_VERIFY_PYTHON??'python3',['-c',`
import json,pikepdf,pymupdf,sys
source=sys.argv[1]
with pikepdf.open(source,attempt_recovery=False) as f:
 assert b'<006600660069>' in f.get_object(14,0).read_bytes()
 assert b'<4181018102>' in f.get_object(4,0).read_bytes()
 assert f.get_object(12,0).read_bytes()[200:206]==bytes([0,3,0,2,0,3])
with pymupdf.open(source) as d:
 assert not d.is_repaired
 text=d[0].get_text()
 assert 'Ωffi🚀' in text
 print(json.dumps({'text':text,'gid':[3,2,3]}))`,saved],{encoding:'utf8'}));
  save('anchors',{sample:sha(sample(base)),source:sha(input),saved:sha(updated),before,reopened,accent,independent});
}));

async function inkBoxes(input) {
  const image=await loadImage(input),canvas=createCanvas(image.width,image.height),ctx=canvas.getContext('2d');
  ctx.fillStyle='#fff';
  ctx.fillRect(0,0,image.width,image.height);
  ctx.drawImage(image,0,0);
  const boxes=[];
  for(let y=0;y<288;y++){
    let low=320,high=0;
    const row=ctx.getImageData(240,image.height-y-1,80,1).data;
    for(let x=240;x<320;x++)if(row[(x-240)*4]<100){low=Math.min(low,x);high=x;}
    if(low>high)continue;
    const prev=boxes.at(-1);
    if(!prev||prev[3]!==y-1)boxes.push([low,y,high,y]);
    else {
      prev[0]=Math.min(low,prev[0]);
      prev[2]=Math.max(high,prev[2]);
      prev[3]=y;
    }
  }
  assert.equal(boxes.length,4);
  return boxes.reverse();
}

test('PDF-S03-015 W2 individual entries, DW2 and implicit vertical origins with punctuation mapped to unchanged outlines',async()=>{
  const records=[];
  for(const [metrics,origins,baselineYs,endYs] of [
    ['explicit',[[260,232],[259,183],[261,119],[262.25,55.5]],[268,221,159,102],[221,164,102,35]],
    ['dw2',[[259.75,221.5],[257.25,154.5],[262.25,82.5],[262.25,15.5]],[268,201,129,62],[201,134,62,-5]],
    ['default',[[259.75,224],[257.25,172],[262.25,115],[262.25,63]],[268,216,159,107],[216,164,107,55]],
  ]){
    const recordsForMetric=[];
    for(const punctuation of [false,true]){
      const bytes=variant({metrics,punctuation}),label=metrics+(punctuation?'-punctuation':'');
      const file=join(out,label+'.pdf');
      writeFileSync(file,bytes);
      const ast=parse(readFileSync(file),{strictPageTree:true,repairPageTree:false});
      const rows=read(ast,{scope:'text',page:1,glyphDetails:true},{environmentBonds}).items.filter(row=>row.writingMode===1);
      const glyphs=rows.flatMap(r=>r.glyphs),codes=rows.flatMap(r=>r.sourceCodes);
      assert.deepEqual(codes.map(c=>c.gid),[3,2,3,2]);
      assert.deepEqual(codes.slice(1,3).map(c=>c.unicode),punctuation?['、','。']:['字','🚀']);
      assert.deepEqual(glyphs.map(g=>g.origin),origins);
      assert.deepEqual(glyphs.map(g=>g.baseline),baselineYs.map(y=>[276,y]));
      assert.deepEqual(glyphs.map(g=>g.endPoint),endYs.map(y=>[276,y]));
      const native=await raster(file,ast,1,1),independent=execFileSync('pdftoppm',['-png','-r','72','-singlefile',file]);
      writeFileSync(join(out,label+'.png'),native);
      writeFileSync(join(out,label+'-poppler.png'),independent);
      const boxes=await inkBoxes(native),expected=await inkBoxes(independent);
      const errors=boxes.map((box,i)=>Math.max(...box.map((v,j)=>Math.abs(v-expected[i][j]))));
      assert.ok(Math.max(...errors)<=1);
      if(punctuation)assert.equal(sha(native),recordsForMetric[0].raster);
      recordsForMetric.push({metrics,punctuation,file:sha(bytes),raster:sha(native),glyphs,codes,boxes,expected,errors});
    }
    records.push(recordsForMetric);
  }
  save('vertical-metrics',{base:sha(sample(base)),records});
});
