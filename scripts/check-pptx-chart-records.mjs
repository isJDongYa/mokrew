// Compare independently packaged engines, including the actual preflight,
// submitted records, persisted ZIP and a new document session per output.
import assert from 'node:assert/strict';
import {unzipSync} from 'fflate';
import {createHash} from 'node:crypto';
import {readFileSync, mkdirSync, writeFileSync} from 'node:fs';
import {resolve, join} from 'node:path';
import {pathToFileURL} from 'node:url';

const [before, after, inputs, out] = process.argv.slice(2);
assert(before && after && inputs && out, 'expected baseline-tree candidate-tree inputs new-directory');
mkdirSync(out);
const sha = data => createHash('sha256').update(data).digest('hex');
const digest = data => sha(JSON.stringify(data));
const input = {
  P078: 'ffab6047dc05c1e96f7ee85452ef534b69aca4824e492d2273ec12c6b1d4be30',
  P138: 'e5f46057a51b17debeb6ea0397051098d3d4f3b23d3ae821a77d7ecef13edcfd',
};
const output = {
  P078: 'ffa970c11d457cec94c67964f6755aba10096baa61e211fe0dc8d93968745a85',
  P138: 'dc6eef2e0e400e4394f809e69ae926d1061a73a806b4c923be98dacbd90bf197',
};
async function verify(tree, version) {
  const root = resolve(tree, 'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime');
  const load = name => import(pathToFileURL(join(root, name+'.js')));
  const {createPptxDocumentSession: open} = await load('session');
  const {withChartCache} = await load('ast/chartSources');
  const result = {};
  const candidate = version === 'candidate';
  const original = withChartCache({kind:'numRef'}, ['42.0','','0',7]);
  const normalized = withChartCache(original, [42,'',0,'']);
  const points = normalized.cache.levels[0];
  assert.deepEqual(points, [{index:0,value:'42'},{index:2,value:'0'}]);
  assert.equal(normalized.cache.count,4);
  assert.notStrictEqual(points[0],original.cache.levels[0][0]);
  if (candidate) assert.strictEqual(points[1],original.cache.levels[0][1]);
  const shifted = withChartCache(normalized, ['',42,0,'']);
  assert.deepEqual(shifted.cache.levels[0], [{index:1,value:'42'},{index:2,value:'0'}]);
  const literals = withChartCache({kind:'strLit'}, ['','A',,'0']);
  assert.deepEqual(literals.cache.levels[0], [{index:0,value:''},{index:1,value:'A'},{index:3,value:'0'}]);
  result.cache = digest([normalized,shifted,literals]);

  for (const [label,key,options] of [
    ['edit','P078',{}], ['selection','P138',{}], ['shared','P138',{dataScope:'shared'}],
    ['reverse','P078',{}], ['categories','P078',{}], ['zero','P078',{}], ['omitted','P078',{}],
  ]) {
    const name = key+'.pptx', bytes = readFileSync(join(inputs,name));
    assert.equal(sha(bytes),input[key]);
    const doc = open(name,bytes);
    try {
      const initial = doc.ast(), state = doc.state();
      const shapeId = key==='P078'?'6':'5';
      const chart = (session, page=1) => session.ast().presentation.slides[page].elements.find(s=>s.id===shapeId);
      const base = chart(doc);
      const value = label==='zero'?0:71;
      const command = {kind:'presentation.setChartData', slideId:'257',shapeId,...options,
        series: base.series.map(({index,values}) => ({index, values:[...values]}))};
      command.series[0].values[1] = value;
      if (label==='reverse') command.series.reverse();
      if (label==='omitted') Object.assign(command.series[0],{name:undefined,categories:undefined,xValues:undefined,bubbleSizes:undefined});
      if (label==='categories') {
        command.series[0].categories = ['Batch 31','QA','Batch 33'];
        command.series[1].categories = [...base.series[1].categories];
      }
      const submitted = structuredClone(command);
      const preflight = doc.preflight(command);
      assert(preflight.changed);
      assert.strictEqual(doc.ast(),initial);
      assert.deepEqual(doc.state(),state);
      const receipt = doc.apply(command,{baseRevision:state.revision});
      assert(receipt.changed);
      assert.deepEqual(command,submitted);
      const live = chart(doc), log = doc.ast().chartDataEdits[0];
      const audit = digest([live.series,log]);
      for (const item of command.series) {
        const entry = log.series.find(s=>s.index===item.index);
        const series = live.series.find(s=>s.index===item.index);
        for (const field of ['values','categories']) {
          if (!item[field]) continue;
          assert(Object.isFrozen(entry[field]) && Object.isFrozen(series[field]));
          if (candidate) assert.strictEqual(entry[field],series[field]);
          assert.notStrictEqual(entry[field],item[field]);
          item[field].fill(field==='values'?1000:'unrelated');
        }
      }
      assert.equal(audit,digest([live.series,log]));
      if (candidate) {
        const cached = s=>s.sources.values.cache.levels[0];
        assert.strictEqual(cached(live.series[1])[0],cached(base.series[1])[0]);
        assert.strictEqual(cached(live.series[0])[0],cached(base.series[0])[0]);
        assert.notStrictEqual(cached(live.series[0])[1],cached(base.series[0])[1]);
      }
      const check = session => {
        const shape=chart(session);
        assert.equal(shape.series[0].values[1],value);
        if (label==='omitted') {
          assert.equal(shape.series[0].name,base.series[0].name);
          assert.deepEqual(shape.series[0].categories,base.series[0].categories);
        }
        assert.equal(shape.series[0].sources.values.cache.levels[0][1].value,String(value));
        assert.equal(shape.workbookAst.sheets[0].cells.B3.value,value);
        if (key==='P138') {
          const peer=chart(session,2), expected=label==='shared'?value:38;
          assert.equal(peer.series[0].values[1],expected);
          assert.equal(peer.workbookAst.sheets[0].cells.B3.value,expected);
        }
        if (label==='categories') {
          assert.equal(shape.workbookAst.sheets[0].cells.A3.value,'QA');
          for(const row of shape.series) assert.equal(row.categories[1],'QA');
        }
      };
      check(doc);
      assert(doc.undo());
      assert.deepEqual(chart(doc).series,base.series);
      assert(doc.redo());
      check(doc);
      // The receipt addresses the logical source. The compiler must identify
      // every physical difference, including any detached workbook and .rels.
      const physical = payload => {
        const original=unzipSync(bytes),written=unzipSync(payload);
        const parts=[...new Set([...Object.keys(original),...Object.keys(written)])].filter(p =>
          !p.endsWith('/') && (!original[p] || !written[p] || !Buffer.from(original[p]).equals(written[p]))).sort();
        assert.deepEqual(doc.lastCompilation().changedParts,parts);
        return parts;
      };
      const incremental=doc.serialize({archiveMode:'incremental'});
      const changedOnDisk=physical(incremental);
      if(label==='edit'||label==='selection') assert.equal(sha(incremental),output[key]);
      const saved=doc.save();
      assert.deepEqual(physical(saved),changedOnDisk);
      assert.notEqual(sha(saved),input[key]);
      const path=join(out,version+'-'+label+'.pptx');
      writeFileSync(path,saved);
      const published = join(out,version+'-'+label+'-incremental.pptx');
      writeFileSync(published,incremental);
      const reader=open(name,readFileSync(published));
      try { check(reader); } finally { reader.close(); }
      const reopened=open(name,readFileSync(path));
      try {
        check(reopened);
        result[label]={audit, output:sha(saved), incremental:sha(incremental), preflight:digest(preflight),
          reopened:digest(chart(reopened).series), changes:receipt.changedParts, changedOnDisk};
      } finally { reopened.close(); }
    } finally { doc.close(); }
  }

  const doc=open('P078.pptx',readFileSync(join(inputs,'P078.pptx')));
  try {
    const state=doc.state(),ast=doc.ast();
    const a={index:0,values:[42,71,52]},b={index:1,values:[35,35,35]};
    for (const [label,series] of [
      ['duplicate',[a,a]],['unknown',[a,{...b,index:99}]],
      ['size',[a,{index:1,values:[35,35]}]],
      ['finite',[a,{index:1,values:[35,NaN,35]}]],
      ['conflict',[{...a,categories:['A','B','C']},{...b,categories:['A','Q','C']}]],
    ]) {
      const cmd={kind:'presentation.setChartData',slideId:'257',shapeId:'6',series};
      for(const action of ['preflight','apply']) {
        assert.throws(()=>doc[action](cmd,{baseRevision:state.revision}),e=>{
          result[label+action]=[e.name,e.message];
          return true;
        });
        assert.deepEqual(doc.state(),state);
        assert.strictEqual(doc.ast(),ast);
      }
    }
  } finally { doc.close(); }
  return result;
}
const reference = await verify(before,'baseline');
const actual = await verify(after,'candidate');
assert.deepEqual(actual,reference);
const lock=tree=>readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim();
writeFileSync(join(out,'report.json'),JSON.stringify({node:process.version,baseline:lock(before),candidate:lock(after),input,reference,actual},null,2));
console.log('Same preflights, records, saved bytes, reopened values and rejections',Object.keys(actual));

