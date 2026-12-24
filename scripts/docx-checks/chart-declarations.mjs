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
const checkFiles = documentCheck('docx', 'chart-declarations');
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
import { chartPart, book, sheet } from '../docx-chart-axis-cases.mjs';

const fixture = 'docx-45-pressure-trends-during-drawdown.docx';
const original = join(checkFiles.fixtures,fixture);
const out = checkFiles.output;
mkdirSync(out,{recursive:true});
const hash = bytes => createHash('sha256').update(bytes).digest('hex');
const copy = join(out,fixture);
writeFileSync(copy,readFileSync(original));
const bytes = readFileSync(copy);
const report = {build:buildId(),source:hash(bytes),cases:[],refused:[]};
const dump = () => writeFileSync(join(out,'declarations.json'),JSON.stringify(report,null,2)+'\n');
const chart = s => s.ast().word.blocks.flatMap(b=>b.runs??[]).find(r=>r.image?.drawingId==='11').image.chart;
const xml = s => strFromU8(s.readPart(chartPart));
const update = change => ({kind:'word.updateChart',drawingId:'11',...change});
const series = change => update({series:[{plotIndex:0,seriesIndex:0,...change}]});
const positions = {t:'top',b:'bottom',l:'left',r:'right',tr:'top-right'};
const axisId = '2226939960';
const spacing = (gapWidth,overlap,percent) => update({plotSpacing:{plotIndex:0,gapWidth,overlap},axisLabelOffset:{axisId,percent}});
const write = (label,stage,input) => {
  const path=join(out,label+'-'+stage+'.docx');
  writeFileSync(path,input);
  return hash(input);
};
async function checkSchema(s,valid) {
  const result=await s.validateSchema(undefined,chartPart);
  assert.equal(result.checkedParts,1);
  assert.equal(result.issueCount===0,valid,JSON.stringify(result.issues[0]));
  return result.issues.map(i=>i.xpath);
}
const source = open(copy,bytes);
assert.ok(source.apply(update({repairAxisIds:true})).changed);
const transitional = source.save();
let strict;
const converted = await source.convertConformance('strict',data=>{strict=data});
assert.equal(converted.ready,true,JSON.stringify(converted.issues));
assert.deepEqual(source.save(),transitional);
assert.deepEqual(unzipSync(strict)[book],unzipSync(transitional)[book]);
assert.ok(strFromU8(unzipSync(strict)[chartPart]).includes('<c:lblOffset val="100%"'));
report.conversion = {issues:converted.issues,chart:converted.parts.find(part=>part.part===chartPart),
  transitional:hash(transitional),strict:hash(strict)};
source.close();
for (const [family,template] of Object.entries({transitional,strict})) {
  const pack=unzipSync(template),base=strFromU8(pack[chartPart]);
  const sample=make=>Buffer.from(zipSync({...pack,[chartPart]:strToU8(make(base))},{mtime:new Date(2026,0,1)}));
  // All inputs get a byte-stable no-op, an adjacent title edit and a
  // cold open with stable diagnostics. Valid cases also modify the target.
  async function trial(ids,tag,make,command,probe,valid=true) {
    const label=family+'-'+tag,input=sample(make);
    let s=open(copy,input);
    assert.equal(s.ast().word.documentFamily,family);
    assert.deepEqual(s.save(),input);
    const prior=await checkSchema(s,valid);
    const record={ids,family,tag,valid,prior,input:write(label,'input',input)};
    const initial=xml(s);
    if(probe)probe(s,false);
    for(const [stage,operation] of [['near',update({title:'Control'})],['edit',command]]) {
      if(!operation) continue;
      const before=s.ast(),raw=s.save();
      assert.ok(s.apply(operation).changed,label);
      const changed=s.ast(),edited=s.save();
      assert.ok(s.undo());assert.equal(s.ast(),before);assert.deepEqual(s.save(),raw);
      assert.ok(s.redo());assert.equal(s.ast(),changed);assert.deepEqual(s.save(),edited);
      record[stage]=write(label,stage,edited);
      s.close();
      const path=join(out,label+'-'+stage+'.docx');
      s=open(path,readFileSync(path));
      assert.deepEqual(s.save(),edited);
      assert.deepEqual(await checkSchema(s,valid),prior);
      if(stage==='near')assert.equal(xml(s),initial.replace('Valve pressure by batch','Control'));
      if(probe)probe(s,stage==='edit');
    }
    s.close();report.cases.push(record);
  }
  const invalid = (ids,tag,make) => trial(ids,tag,make,null,null,false);
  const token = (name,value) => '<c:'+name+(value===undefined?'':' val="'+value+'"')+'/>';
  const blank = ['gap','span','zero'];
  const positionKeys=Object.keys(positions);
  for(const [i,key] of [...positionKeys,undefined].entries()) {
    const target=positionKeys[(i+1)%5], mode=i===5?undefined:blank[i%3], next=i===5?'gap':blank[(i+1)%3];
    const initialKey=key??'r', initialMode=mode??'zero';
    await trial('GC-189 GC-190 GC-194 GC-195','legend-'+i,
      x=>x.replace('<c:legendPos val="b"/>',token('legendPos',key))
        .replace('<c:dispBlanksAs val="gap"/>',token('dispBlanksAs',mode)),
      update({legend:{position:positions[target]},displayBlanksAs:next}),(s,changed)=>{
        assert.equal(chart(s).legend.position,positions[changed?target:initialKey]);
        assert.equal(chart(s).displayBlanksAs,changed?next:initialMode);
        if(changed) {
          assert.ok(xml(s).includes(token('legendPos',target)));
          assert.ok(xml(s).includes(token('dispBlanksAs',next)));
        }
      });
  }
  await trial('GC-190 GC-195','order',x=>x.replace('<c:legendPos val="b"/>','')
    .replace('<c:dispBlanksAs val="gap"/>','<c:showDLblsOverMax val="1"/>'),
    update({legend:{position:'top-right'},displayBlanksAs:'gap',plotVisibleOnly:false}),(s,changed)=>{
      if(changed)assert.match(xml(s),/<c:legendPos val="tr"\/><c:overlay val="0"\/><\/c:legend><c:plotVisOnly val="0"\/><c:dispBlanksAs val="gap"\/><c:showDLblsOverMax/u);
    });
  for(const [tag,ids] of [['legendPos','GC-189 GC-190'],['dispBlanksAs','GC-194 GC-195']]){
    for(const [kind,body] of [['unknown',token(tag,'invalid')],['child','<c:'+tag+'><c:v>7</c:v></c:'+tag+'>']]) {
      await invalid(ids,tag+'-'+kind,x=>x.replace(token(tag,tag==='legendPos'?'b':'gap'),body));
    }
  }
  const percentTags=[['gapWidth',0,500,'GC-046 GC-047 GC-048','GC-213'],['overlap',-100,100,'GC-049 GC-050 GC-051','GC-214'],
    ['lblOffset',0,1000,'GC-178 GC-179 GC-180','GC-218']];
  const inject=(x,key,value)=>key==='lblOffset'?x.replace(/<c:lblOffset [^>]+\/>/u,token(key,value))
    :x.replace('<c:axId ',token(key,value)+'<c:axId ');
  for (const [key,min,max,ids,plainId] of percentTags) {
    const pick=s=>key==='lblOffset'?chart(s).axes[0].labelOffset:chart(s).plots[0][key];
    const change=amount=>key==='lblOffset'?update({axisLabelOffset:{axisId,percent:amount}})
      :update({plotSpacing:{plotIndex:0,[key]:amount}});
    for(const suffix of ['%','']) {
      const code=suffix?ids:plainId;
      for(const v of [min,max,min-1,max+1]){
        const name=key+'-'+(suffix?'percent':'integer')+'-'+v;
        const transform=x=>inject(x,key,String(v)+suffix);
        if(v<min||v>max||(!suffix&&family==='strict')) {
          await invalid(code,name,transform);
        }else{
          const target=v===min?max:min;
          await trial(code,name,transform,change(target),(s,edited)=>{
            assert.equal(pick(s),edited?target:v);
            assert.ok(xml(s).includes(token(key,edited?target+'%':String(v)+suffix)));
          });
        }
      }
    }
    await trial(ids,key+'-default',x=>inject(x,key,undefined),change(17),(s,edited)=>{
      assert.equal(pick(s),edited?17:({gapWidth:150,overlap:0,lblOffset:100})[key]);
    });
    await invalid(ids,key+'-fraction',x=>inject(x,key,'0.5%'));
  }
  await trial('GC-048','gapDepth',x=>x.replaceAll('c:barChart','c:bar3DChart')
    .replace('<c:axId ','<c:gapDepth/><c:axId '),update({plotSpacing:{plotIndex:0,gapWidth:1,gapDepth:499}}),
    (s,edited)=>assert.equal(chart(s).plots[0].gapDepth,edited?499:150));
  const changing=series({values:[41,42,43],categories:['One','Two','Three']});
  const opaque='<v:axId xmlns:v="urn:mokrew:test" val="-11"/>';
  const ext='<c:extLst><c:ext uri="urn:point">'+opaque+'</c:ext><c:ext>'+opaque+'</c:ext></c:extLst>';
  const insertExtension=(x,raw)=>x.replace('</c:numCache>',raw+'</c:numCache>');
  for(const [key,data] of [['empty','<c:extLst/>'],['opaque',ext]]) {
    await trial('GC-005 GC-006','extension-'+key,x=>insertExtension(x,data),changing,(s,edited)=>{
      assert.ok(xml(s).includes(data+'</c:numCache>'));
      assert.deepEqual(chart(s).plots[0].series[0].values,edited?[41,42,43]:[42,39,52]);
    });
  }
  for(const [key,child] of [['no-content','<c:ext uri="urn:a"/>'],
    ['two','<c:ext>'+opaque+opaque+'</c:ext>'],['other',opaque]]) {
    await invalid(key==='other'?'GC-006':'GC-005','extension-'+key,x=>insertExtension(x,'<c:extLst>'+child+'</c:extLst>'));
  }
  for (const [type,group,cacheId,refId] of [['num','val','GC-008','GC-009'],['str','cat','GC-012','GC-013']]) {
    const refName=type+'Ref',litName=type+'Lit',cacheName=type+'Cache';
    const numeric=type==='num';
    const needle=base.match(new RegExp('<c:'+group+'>.*?</c:'+group+'>','su'))[0];
    const formula=needle.match(/<c:f>.*?<\/c:f>/su)[0];
    const cache=needle.match(new RegExp('<c:'+cacheName+'>(.*?)</c:'+cacheName+'>','su'));
    const wrap=(name,content)=>content?'<c:'+name+'>'+content+'</c:'+name+'>':'<c:'+name+'/>';
    const replace=inside=>x=>x.replace(needle,wrap(group,inside));
    const value=numeric?[4,5,6]:['North','South','East'];
    const command=series(numeric?{values:value}:{categories:value});
    const field=numeric?'values':'categories';
    const fresh=(s,edited)=>{
      if(!edited)return;
      const item=chart(s).plots[0].series[0];
      assert.deepEqual(item[field],value);
      const address=numeric?item.valueFormula:item.categoryFormula;
      if(address) {
        const table=strFromU8(unzipSync(s.readPart(book))[sheet]);
        for(const [index,v] of value.entries()){
          const point=table.match(new RegExp('<c r="'+(numeric?'B':'A')+(index+2)+'".*?</c>','u'))[0];
          assert.ok(point.includes('>'+v+'<'));
        }
      }
    };
    for(const [key,inside] of [['empty',''],['full',cache[1]+ext]]) {
      const literal=replace(wrap(litName,inside));
      await trial(cacheId+(numeric?' GC-010':''),litName+'-'+key,literal,command,(s,edited)=>{
        fresh(s,edited);
        assert.ok(xml(s).includes('<c:'+litName));
        if(edited)assert.match(xml(s),new RegExp('<c:'+litName+'>(?:<c:formatCode>General</c:formatCode>)?<c:ptCount val="3"/>','u'));
        if(inside)assert.ok(xml(s).includes(ext+'</c:'+litName+'>'));
        assert.equal(hash(s.readPart(book)),hash(pack[book]));
      });
    }
    await trial(refId+' '+cacheId+(numeric?' GC-010':''),refName+'-full',
      replace(wrap(refName,formula+cache[0]+ext)),command,(s,edited)=>{
        fresh(s,edited);assert.ok(xml(s).includes(ext+'</c:'+refName+'>'));
      });
    await trial(refId,refName+'-noCache',replace(wrap(refName,formula+ext)),command,(s,edited)=>{
      fresh(s,edited);assert.ok(xml(s).includes(ext+'</c:'+refName+'>'));
    });
    const cacheAt=inside=>replace(wrap(refName,formula+wrap(cacheName,inside)));
    await trial(cacheId,cacheName+'-empty',cacheAt(''),command,fresh);
    await trial('GC-003 '+cacheId,cacheName+'-implicitCount',cacheAt(cache[1].replace(token('ptCount',3),'')),command,
      (s,edited)=>{
        fresh(s,edited);
        if(edited)assert.match(xml(s),new RegExp('<c:'+cacheName+'>(?:<c:formatCode>General</c:formatCode>)?<c:ptCount val="3"/>','u'));
      });
    if(numeric) {
      for(const [bad,make] of [['invalid-idx',cacheAt('<c:pt idx="3"><c:v>9</c:v></c:pt>')],['no-count-attribute',cacheAt('<c:ptCount/>')],
        ['rectangle',replace(wrap(refName,formula.replace('$B$4','$C$4')))],
        ['external',replace(wrap(refName,formula.replace('Review Data','[other.xlsx]Review Data')))]]){
        const s=open(copy,sample(make)),before=s.ast(),raw=s.save(),status=s.state();
        assert.throws(()=>s.apply(command),/chart cache index|numeric cell reference/iu);
        assert.equal(s.ast(),before);assert.deepEqual(s.save(),raw);assert.deepEqual(s.state(),status);
        report.refused.push({family,bad,unchanged:true,command});s.close();
      }
    }
    for(const [key,inside] of [['noFormula',cache[0]],['lateFormula',cache[0]+formula],['doubleCache',formula+cache[0]+cache[0]],
      ['doubleFormula',formula+formula],['lateCache',formula+ext+cache[0]]]){
      await invalid(refId,refName+'-'+key,replace(wrap(refName,inside)));
    }
    for(const [key,inside] of [['lateCount',cache[1]+token('ptCount',3)],['earlyExtension',ext+cache[1]],
      ['unexpected','<c:v>0</c:v>'],['doubleExtension',ext+ext]]){
      await invalid(cacheId,cacheName+'-'+key,cacheAt(inside));
    }
    if(numeric) {
      await invalid(cacheId,'numCache-formatOrder',cacheAt(cache[1]+'<c:formatCode>0</c:formatCode>'));
      await invalid('GC-010','emptyVal',replace(''));
      await invalid('GC-010','doubleSource',replace(wrap(refName,formula+cache[0])+wrap(litName,cache[1])));
    }
  }
  const linked=base.match(/<c:tx><c:strRef>.*?<\/c:strRef><\/c:tx>/su)[0];
  const titleValue='<c:v>Original</c:v>';
  for (const [tag,initial] of [['literal',titleValue],['linked',linked.slice(6,-7)]]) {
    await trial('GC-020','series-title-'+tag,x=>x.replace(linked,'<c:tx>'+initial+'</c:tx>'),series({name:'Revised'}),
      (s,edited)=>{
        const item=chart(s).plots[0].series[0];
        assert.equal(item.name,edited?'Revised':tag==='literal'?'Original':'Measured');
        assert.equal(item.nameFormula,tag==='literal'?undefined:"'Review Data'!$B$1");
        assert.equal(hash(s.readPart(book))===hash(pack[book]),!edited||tag==='literal');
      });
  }
  await invalid('GC-020','series-title-double',x=>x.replace(linked,linked.replace('</c:tx>',titleValue+'</c:tx>')));
  await invalid('GC-020','series-title-none',x=>x.replace(linked,'<c:tx/>'));
  for(const [id,raw] of ['true','false','1','0',undefined].entries()) {
    const truth=raw!=='false'&&raw!=='0';
    await trial('GC-001','boolean-'+id,x=>x.replace(/<c:overlay val="0"\/><\/c:legend>/u,
      token('overlay',raw)+'</c:legend>'+token('plotVisOnly',raw)),update({legend:{overlay:!truth},plotVisibleOnly:!truth}),
      (s,edited)=>{
        assert.equal(chart(s).legend.overlay,edited?!truth:truth);
        assert.equal(chart(s).plotVisibleOnly,edited?!truth:truth);
      });
  }
  await invalid('GC-001','boolean-invalid',x=>x.replace('</c:legend>','</c:legend><c:plotVisOnly val="off"/>'));
  await invalid('GC-001','boolean-content',x=>x.replace('</c:legend>','</c:legend><c:plotVisOnly><c:v>1</c:v></c:plotVisOnly>'));
  const editFormat=x=>x.replace('<c:pt idx="0"><c:v>42</c:v></c:pt><c:pt idx="1"><c:v>39</c:v></c:pt>',
    '<c:pt idx="1" formatCode="0.0"><c:v>39</c:v></c:pt><c:pt idx="0" formatCode="0.00"><c:v>42</c:v></c:pt>');
  await trial('GC-007 GC-011','formatCode',editFormat,changing,(s,edited)=>{
    assert.ok(xml(s).includes('<c:pt idx="0" formatCode="0.00"><c:v>'+(edited?'41':'42')+'</c:v></c:pt>'));
    assert.ok(xml(s).includes('<c:pt idx="1" formatCode="0.0"><c:v>'+(edited?'42':'39')+'</c:v></c:pt>'));
    assert.deepEqual(chart(s).plots[0].series[0].categories,edited?['One','Two','Three']:['Batch 31','Batch 32','Batch 33']);
  });
  for(const [type,value,ids] of [['num','42','GC-007'],['str','Batch 31','GC-011']]){
    const v='<c:v>'+value+'</c:v>',point='<c:pt idx="0">'+v+'</c:pt>';
    for(const [label,change] of [['no-idx','<c:pt>'+v+'</c:pt>'],['empty','<c:pt idx="0"/>'],['duplicate',point.replace(v,v+v)],
      ['negative',point.replace('"0"','"-1"')],['overflow',point.replace('"0"','"4294967296"')]]){
      await invalid(ids,type+'-'+label,x=>x.replace(point,change));
    }
  }
  for(const [label,change] of [['zero','0'],['maximum','4294967295']]){
    const swap=x=>x.replaceAll(axisId,change);
    await trial('GC-003','unsigned-'+label,swap,series({values:[48,47,41]}),(s,edited)=>{
      assert.equal(chart(s).axes[0].id,change);
      assert.equal(chart(s).axes[1].crossesAxisId,change);
      assert.equal(chart(s).plots[0].axisIds[0],change);
      assert.deepEqual(chart(s).plots[0].series[0].values,edited?[48,47,41]:[42,39,52]);
    });
  }
  for(const [label,raw] of [['absent','<c:ptCount/>'],['negative',token('ptCount','-1')],['overflow',token('ptCount',4294967296)]]){
    await invalid('GC-003','ptCount-'+label,x=>x.replace(token('ptCount',3),raw));
  }
  for(const [i,bad] of [spacing(501,0,100),spacing(0,-101,100),spacing(0,100,-1),spacing(0,100,1001),
    update({plotSpacing:{plotIndex:0,gapDepth:30}}),update({axisLabelOffset:{axisId:'2180972856',percent:17}}),
    update({legend:{overlay:'false'}}),update({plotVisibleOnly:'0'}),update({displayBlanksAs:'bridge'}),update({legend:{position:'over'}})].entries()){
    const s=open(copy,template),before=s.ast(),bytes=s.serialize(),status=s.state();
    assert.throws(()=>s.apply(bad),/percentage|category|Incompatible|Unknown|boolean/u);
    assert.equal(s.ast(),before);assert.deepEqual(s.state(),status);assert.deepEqual(s.save(),bytes);
    report.refused.push({family,i,unchanged:true,command:bad});s.close();
  }
  dump();
  console.log(family,report.cases.filter(i=>i.family===family).length);
}
assert.equal(buildId(),report.build);
assert.deepEqual(readFileSync(original),bytes);
dump();
