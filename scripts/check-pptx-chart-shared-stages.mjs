// Run with a baseline tree, a candidate, the A-14 inputs directory, and
// a new output directory. Every modified specimen is an in-memory copy.
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {resolve,join} from 'node:path';
import {pathToFileURL} from 'node:url';
import {unzipSync,zipSync} from 'fflate';

const [left,right,inputs,out] = process.argv.slice(2);
assert(left && right && inputs && out);
mkdirSync(out);
const sha = data => createHash('sha256').update(data).digest('hex');
const digest = value => sha(JSON.stringify(value));
const name='P138.pptx';
const native=readFileSync(join(inputs,name));
assert.equal(sha(native),'e5f46057a51b17debeb6ea0397051098d3d4f3b23d3ae821a77d7ecef13edcfd');
const specimen = ({pages=[],locked,corrupt,duplicate}={}) => {
  if (!pages.length && !locked && !corrupt && !duplicate) return native;
  const parts=unzipSync(native);
  function alter(path, op) {
    const src=Buffer.from(parts[path]).toString();
    const changed=op(src);
    assert.notEqual(changed,src);
    parts[path]=Buffer.from(changed);
  }
  for (const page of pages) alter('ppt/slides/slide'+page+'.xml', src => {
    const [frame] = src.match(/<p:graphicFrame>.*?<\/p:graphicFrame>/su);
    const copy=frame.replace('p:cNvPr id="5"','p:cNvPr id="95"')
      .replace(/a16:creationId id="[^"]+"/u,'a16:creationId id="{C3ED001'+page+'-D7E1-47AF-BEE1-BD17FC392096}"')
      .replace('x="838200"', 'x="840000"');
    assert(copy.includes('p:cNvPr id="95"'));
    return src.replace(frame,frame+copy);
  });
  if(locked) alter('ppt/slides/slide3.xml',src=>src.replace('<p:cNvGraphicFramePr />',
    '<p:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" noSelect="1"/></p:cNvGraphicFramePr>'));
  if(corrupt) alter('ppt/slides/charts/chart2.xml',src=>src.replace('<c:v>38</c:v>','<c:v>37</c:v>'));
  if(duplicate) alter('ppt/slides/charts/chart1.xml',src=>src.replace('<c:idx val="1"/>','<c:idx val="0"/>'));
  return zipSync(parts,{mtime:new Date(2001,0,1)});
};
const fixtures = {
  original:native, same:specimen({pages:[2]}), other:specimen({pages:[3]}),
  both:specimen({pages:[2,3]}), locked:specimen({locked:true}), stale:specimen({corrupt:true}),
  duplicate:specimen({duplicate:true}),
};
const charts = doc=>doc.ast().presentation.slides.slice(1,3)
  .flatMap(page=>page.elements.filter(s=>s.type==='chart').map(item=>({page:page.id,item})));
const command = (value,slideId='257',shapeId='5')=>({
  kind:'presentation.setChartData',slideId,shapeId,dataScope:'shared',
  series:[{index:0,values:[42,value,50]},{index:1,values:[40,35,46]}],
});
function expectAll(doc, count, value) {
  const list=charts(doc);
  assert.equal(list.length,count);
  for (const {item} of list) {
    assert.equal(item.workbookAst.sheets[0].cells.B3.value,value);
    assert.deepEqual(item.series[0].values,[42,value,50]);
    assert.equal(item.series[0].sources.values.cache.levels[0][1].value,String(value));
    assert.deepEqual(item.series[1].values,[40,35,46]);
    assert.equal(item.detachedData,undefined);
  }
  assert.equal(new Set(list.map(({item})=>item.sourceWorkbook.partPath)).size,1);
}
function validation(validate) {
  const good=[
    [{index:0,values:[0,'',null,1]}],
    [{index:0,name:''}],
    [{index:1,xValues:[1,2],yValues:[3,4],bubbleSizes:[0,5]}],
    [{index:0,categories:['0','','六'],values:[1,2,3]}],
    [{index:1,values:[],xValues:[]}],
    [{index:0,values:[2],yValues:[3]}],
    [{index:0,categories:['a',,'b'],values:[1,2,3]}],
  ];
  const bad=[
    [], [null], [{index:-1,values:[1]}], [{index:0}], [{index:0,name:1}],
    [{index:0,categories:[2],values:[2]}], [{index:0,values:1}],
    [{index:0,values:[1,NaN]}], [{index:0,values:[1,Infinity]}],
    [{index:0,values:[1,,'']}], [{index:0,values:[true]}], [{index:0,values:['3']}],
    [{index:0,bubbleSizes:[1,-1]}], [{index:0,categories:['A'],values:[]}],
    [{index:0,categories:['A'],values:[1,2],xValues:[NaN]}],
    [{index:0,categories:['A'],values:[1,2],bubbleSizes:[-3]}],
    [{index:0,name:'x'},{index:0,values:[2]}],
  ];
  const accepted=good.map(list=>validate(list));
  assert.deepEqual(accepted[0][0].values,[0,'','',1]);
  assert.deepEqual(accepted[2][0].values,[3,4]);
  assert.deepEqual(accepted[5][0].values,[2]);
  const errors=[];
  for (const list of bad) assert.throws(()=>validate(list),e=>!!errors.push([e.name,e.message]));
  assert.match(errors.at(-3)[1],/must be finite/u);
  assert.match(errors.at(-2)[1],/Bubble sizes/u);
  return {accepted,errors};
}
async function exercise(tree, version) {
  const runtime=resolve(tree,'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime');
  const load=file=>import(pathToFileURL(join(runtime,file+'.js')));
  const {createPptxDocumentSession:open}=await load('session');
  const {validateChartSeries}=await load('presentation/editorChart');
  const result={validation:validation(validateChartSeries),accepted:{},rejected:{}};
  for(const [key,count] of [['original',2],['same',3],['other',3],['both',4]]) {
    const doc=open(name,fixtures[key]);
    const history=[];
    try {
      expectAll(doc,count,38);
      for(const cmd of [command(71),command(0,'258',count>2 && key!=='same'?'95':'5'),command(45)]) {
        const before=doc.ast(), state=doc.state();
        const dry=doc.preflight(cmd);
        assert(dry.changed);
        assert.strictEqual(doc.ast(),before);
        assert.deepEqual(doc.state(),state);
        const receipt=doc.apply(cmd,{baseRevision:state.revision});
        assert(receipt.changed);
        expectAll(doc,count,cmd.series[0].values[1]);
        const chartDataEdits=doc.ast().chartDataEdits;
        assert.equal(chartDataEdits.length,count*(history.length+1));
        const batch=chartDataEdits.slice(-count);
        assert.equal(new Set(batch.map(e=>e.sharedBinding.publication)).size,1);
        history.push({preflight:digest(dry), ledger:digest(chartDataEdits),changedParts:receipt.changedParts});
      }
      for(const value of [0,71,38]) {assert(doc.undo());expectAll(doc,count,value);}
      assert(!doc.undo());
      for(const value of [71,0,45]) {assert(doc.redo());expectAll(doc,count,value);}
      assert(!doc.redo());
      const hashes={};
      for(const mode of ['incremental','full']) {
        const data=mode==='incremental'?doc.serialize({archiveMode:mode}):doc.save();
        const path=join(out,[version,key,mode].join('-')+'.pptx');
        writeFileSync(path,data);
        const reopened=open(name,readFileSync(path));
        try {expectAll(reopened,count,45);} finally {reopened.close();}
        hashes[mode]=sha(data);
      }
      result.accepted[key]={count,history,hashes};
    } finally {doc.close();}
  }
  for(const [key,reason] of [
    ['locked',/cannot be edited safely/u],['stale',/cache does not match/u],['duplicate',/not found/u],
  ]) {
    const doc=open(name,fixtures[key]);
    try {
      const initial=doc.ast(),state=doc.state(),errors=[];
      for(const action of ['preflight','apply']) {
        assert.throws(()=>doc[action](command(71),{baseRevision:state.revision}),e=>{
          assert.match(e.message,reason);
          errors.push([e.name,e.message]);
          return true;
        });
        assert.strictEqual(doc.ast(),initial);
        assert.deepEqual(doc.state(),state);
        assert(!doc.undo());
        assert.deepEqual(Buffer.from(doc.serialize()),Buffer.from(fixtures[key]));
      }
      result.rejected[key]=errors;
    } finally {doc.close();}
  }
  return result;
}
const baseline=await exercise(left,'baseline');
const candidate=await exercise(right,'candidate');
assert.deepEqual(candidate,baseline);
const lock=p=>readFileSync(join(p,'tree-lock.sha256'),'utf8').trim();
const inputsBySha=Object.fromEntries(Object.entries(fixtures).map(([k,v])=>[k,sha(v)]));
writeFileSync(join(out,'results.json'),JSON.stringify({node:process.version,locks:[lock(left),lock(right)],inputsBySha,baseline,candidate},null,2));
console.log('Validated series and shared edits',Object.keys(candidate.accepted),Object.keys(candidate.rejected));

