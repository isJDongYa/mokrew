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
import { installed, buildId, documentCheck } from '../document-check.mjs';
const checkFiles = documentCheck('docx', 'chart-axes');
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve, posix } from 'node:path';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');

import {chartPart, book, sheet, missingPoint} from '../docx-chart-axis-cases.mjs';

const fixtures = checkFiles.fixtures;
const out = checkFiles.output;
mkdirSync(out, { recursive: true });
const hash = bytes => createHash('sha256').update(bytes).digest('hex');
const report = { build: buildId(), sources: {}, cases: [], refused: [] };
const reportFile = join(out, 'chart-axes.json');
const dump = () => writeFileSync(reportFile, JSON.stringify(report, null, 2) + '\n');
const main = 'word/document.xml', rel = 'word/_rels/document.xml.rels';
const sourceFiles = { D069: 'docx-45-pressure-trends-during-drawdown.docx', D083: 'docx-52-caption-note-register.docx' };
const signed = ['-2068027336', '-2113994440'], unsigned = ['2226939960', '2180972856'];
const title = 'Valve pressure by batch', labels = ['Batch 31', 'Batch 32', 'Batch 33'];
const update = properties => ({kind:'word.updateChart', drawingId:'11', ...properties});
const row = props => ({plotIndex:0, seriesIndex:0, ...props});
const drawings = s => s.ast().word.blocks.flatMap(b => b.runs ?? []).map(r => r.image).filter(i => i?.drawingKind==='chart');
const relationPart = part => posix.join(posix.dirname(part), '_rels', posix.basename(part)+'.rels');
const xml = (entries,part) => strFromU8(entries[part]);
const diff = (a,b) => [...new Set([...Object.keys(a),...Object.keys(b)])]
  .filter(k=>!a[k] || !b[k] || hash(a[k])!==hash(b[k])).sort();
function relation(parts, owner, id, type, target) {
  const lines = xml(parts,relationPart(owner)).match(/<Relationship\s[^>]+>/gu);
  const matches = lines.filter(tag=>tag.includes('Id="'+id+'"'));
  assert.equal(matches.length,1);
  const [line] = matches;
  assert.ok(line.includes('/'+type+'"'));
  assert.doesNotMatch(line,/TargetMode="External"/u);
  const path = line.match(/Target="([^"]+)"/u)[1];
  assert.equal(posix.resolve('/',posix.dirname(owner),path).slice(1),target);
  assert.ok(parts[target]);
}
function verify(s, {inserted=false, ids=signed, text=title, categories=labels, data=[42,39,52], name='Measured'}={}) {
  const doc = unzipSync(s.serialize()), figure = drawings(s)[inserted ? 1 : 0];
  const {partPath:part, drawingId, relationshipId, chart} = figure;
  assert.equal(chart.title,text);
  assert.equal(chart.workbook.kind,'embedded');
  const {partPath:wb, relationshipId:childId} = chart.workbook;
  if (!inserted) {
    assert.equal(drawingId,'11');assert.equal(part,chartPart);assert.equal(wb,book);
  } else {
    assert.notEqual(drawingId,'11');assert.notEqual(part,chartPart);assert.notEqual(wb,book);
  }
  relation(doc,main,relationshipId,'chart',part);
  relation(doc,part,childId,'package',wb);
  assert.ok(xml(doc,main).includes('r:id="'+relationshipId+'"'));
  assert.ok(xml(doc,part).includes('r:id="'+childId+'"'));
  const first = chart.plots[0];
  assert.equal(first.type,'bar');
  assert.deepEqual(first.axisIds,ids);
  const axes=chart.axes.map(a=>[a.type,a.id,a.crossesAxisId]);
  assert.deepEqual(axes,[['category',ids[0],ids[1]],['value',ids[1],ids[0]]]);
  const wbParts=unzipSync(doc[wb]), worksheet=xml(wbParts,sheet);
  const sheetName = inserted ? 'Sheet1' : 'Review Data';
  const sheetTag=xml(wbParts,'xl/workbook.xml').match(/<sheet [^>]*>/u)[0];
  assert.ok(sheetTag.includes('name="'+sheetName+'"'));
  relation(wbParts,'xl/workbook.xml',sheetTag.match(/r:id="([^"]+)"/u)[1],'worksheet',sheet);
  const cells=Object.fromEntries([...worksheet.matchAll(/<c r="([A-Z][1-4])"[^>]*>(.*?)<\/c>/gu)]
    .map(([,id,text])=>[id,text.match(/<(?:v|t)(?: [^>]*)?>([^<]+)<\//u)?.[1]]));
  if(!inserted) {
    assert.match(worksheet,/<f>D4<\/f>/u);
    assert.deepEqual([cells.D2,cells.D3,cells.D4],['46','47','58']);
  }
  const ref = inserted ? 'Sheet1!' : "'Review Data'!";
  const overview = s.read({scope:'charts',id:drawingId,limit:2}).word.items;
  assert.equal(first.series.length,2);
  const summaries=first.series.map((item,i)=>{
    const col=i ? inserted ? 'D':'C' : 'B', catCol=i&&inserted ? 'C':'A';
    const seriesName=i ? inserted ? 'Dropped':'Release floor' : name;
    const values=i ? inserted ? [1,2,5] : [35,35,35] : data;
    const expected=[ref+'$'+col+'$1',ref+'$'+catCol+'$2:$'+catCol+'$4',ref+'$'+col+'$2:$'+col+'$4'];
    assert.deepEqual([item.index,item.order,item.name],[i,i,seriesName]);
    assert.deepEqual([item.nameFormula,item.categoryFormula,item.valueFormula],expected);
    assert.equal(cells[col+'1'],seriesName);
    assert.deepEqual(item.values,values.filter(n=>n!==null));
    assert.deepEqual(item.categories,categories.filter(n=>n!==null));
    assert.deepEqual([overview[i].categoryCount,overview[i].valueCount],[3,3]);
    if(categories.includes(null))assert.deepEqual(overview[i].categoryIndexes,[0,2]);
    if(values.includes(null))assert.deepEqual(overview[i].valueIndexes,[0,2]);
    const points=offset=>s.read({scope:'charts',id:drawingId,plotIndex:0,seriesIndex:i,offset,limit:2}).word;
    const start=points(0),end=points(1);
    assert.deepEqual([start.total,start.nextOffset,end.total,end.nextOffset],[3,2,3,undefined]);
    assert.deepEqual(start.items[1],end.items[0]);
    const table=[start.items[0],...end.items].map(({index,category,value},j)=>{
      assert.equal(index,j);
      assert.equal(category,categories[j]??undefined);
      assert.equal(value,values[j]??undefined);
      assert.equal(cells[catCol+(j+2)],category);
      assert.equal(cells[col+(j+2)],value===undefined?undefined:String(value));
      return [index,category??null,value??null];
    });
    return {index:i,name:seriesName,formulas:expected,points:table};
  });
  return {drawingId,relationshipId,part,childId,wb,axes,title:chart.title,series:summaries};
}
const issues = async s => (await s.validateSchema()).issues.map(i=>i.part+'#'+i.xpath).sort();
async function apply(s,label,command,expect,modified) {
  const original = s.ast(), input = s.serialize(), prior = await issues(s);
  const receipt = s.apply(command), current = s.ast();
  assert.ok(receipt.changed && receipt.changedNodeIds.length);
  const values = verify(s,expect);
  assert.ok(s.undo());
  assert.equal(s.ast(),original);
  assert.deepEqual(s.serialize(),input);
  assert.ok(s.redo());
  assert.equal(s.ast(),current);
  assert.deepEqual(verify(s,expect),values);
  const path = join(out,label+'.docx'), bytes = s.saveAs(path);
  const a=unzipSync(input), b=unzipSync(bytes);
  const changed=diff(a,b);
  const {part,wb} = values;
  const expected=modified==='insert'?[main,rel,'[Content_Types].xml',part,relationPart(part),wb]
    :modified==='series'?[part,wb]:[part];
  assert.deepEqual(changed,expected.sort());
  const childChanges = modified==='insert'?undefined:diff(unzipSync(a[wb]),unzipSync(b[wb]));
  if (childChanges) assert.deepEqual(childChanges,modified==='series'?[sheet]:[]);
  writeFileSync(path,bytes);
  s.close();
  const cold = open(path,readFileSync(path));
  assert.deepEqual(verify(cold,expect),values);
  const schema=await issues(cold);
  assert.deepEqual(schema,command.repairAxisIds?prior.filter(i=>!i.startsWith(chartPart+'#')):prior);
  assert.deepEqual(cold.save(),bytes);
  report.cases.push({label,kind:command.kind,changed,childChanges,values,input:hash(input),saved:hash(bytes),
    schema,prior,undo:true,redo:true,saveAs:true,reopen:true});
  dump();
  console.log(label,'OK');
  return cold;
}
const repair=update({repairAxisIds:true});
for(const [id,file] of Object.entries(sourceFiles)){
  const path = join(out,file), bytes=readFileSync(join(fixtures,file));
  writeFileSync(path,bytes);
  const copy = readFileSync(path);
  const original = open(path,copy);
  const chartIssues=(await original.validateSchema()).issues.filter(i=>i.part===chartPart);
  assert.equal(chartIssues.length,6);
  for(const issue of chartIssues)assert.match(issue.detail,/xs:unsignedInt/u);
  report.sources[id]={file,sha256:hash(bytes),chartIssues:chartIssues.map(i=>i.xpath),original:verify(original)};
  assert.deepEqual(original.save(),copy);
  const repaired=await apply(original,id+'-repair',repair,{ids:unsigned},'chart');
  assert.equal(repaired.apply(repair).changed,false);
  repaired.close();
  const text='Pressure review';
  (await apply(open(path,copy),id+'-title',update({title:text}),{text},'chart')).close();
  const change={name:'Comparison',categories:['Head','Middle','Tail'],values:[46,47,58]};
  (await apply(open(path,copy),id+'-series',update({series:[row(change)]}),
    {...change,data:change.values},'series')).close();
  const gap=Buffer.from(zipSync(missingPoint(unzipSync(copy))));
  const sparse=open(path,gap),categories=['Batch 31',null,'Batch 33'];
  verify(sparse,{categories,data:[42,null,52]});
  const data=[43,null,61];
  (await apply(sparse,id+'-sparse',update({embeddedSeries:row({values:data})}),{categories,data},'series')).close();
  if(id==='D069'){
    const source=open(path,copy),categories=['Pump','Return','Reserve'];
    const series=[{name:'Stage totals',categories,values:[12,7,5]},{name:'Dropped',categories,values:[1,2,5]}];
    const intro={inserted:true,text:'Crew staging',ids:['100001','100002'],categories,name:series[0].name,data:series[0].values};
    const added=await apply(source,id+'-insert',{kind:'word.insertChart',title:intro.text,chartType:'bar',series,
      afterParagraphId:source.ast().word.blocks.find(b=>b.text?.startsWith('Batch 33')).id},intro,'insert');
    const drawingId=drawings(added)[1].drawingId;
    verify(added);
    const rerun=await apply(added,id+'-after-save-as',update({drawingId,embeddedSeries:row({values:[5,0,15]})}),
      {...intro,data:[5,0,15]},'series');
    verify(rerun);
    rerun.close();
    for(const [label,modify,reason] of [
      ['dangling',x=>x.replace(/<c:crossAx val="[^"]+"/u,'<c:crossAx val="82"'),/Dangling/iu],
      ['collision',x=>x.replaceAll(signed[1],unsigned[0]),/collide/iu],
      ['overflow',x=>x.replaceAll(signed[0],'-2147483649'),/32-bit/u],
    ]){
      const pack=unzipSync(copy);
      pack[chartPart]=strToU8(modify(xml(pack,chartPart)));
      const s=open(path,Buffer.from(zipSync(pack)));
      const doc=s.ast(),state=s.state(),saved=s.serialize();
      assert.throws(()=>s.apply(repair),reason);
      assert.equal(s.ast(),doc);assert.deepEqual(s.state(),state);assert.deepEqual(s.serialize(),saved);
      report.refused.push({id,label,unchanged:true,sha256:hash(saved)});
      s.close();
    }
  }
  assert.deepEqual(readFileSync(path),bytes);
  assert.deepEqual(readFileSync(join(fixtures,file)),bytes);
}
assert.equal(report.build,buildId());
dump();
