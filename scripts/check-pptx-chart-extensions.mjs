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
import { tree } from './document-check.mjs';
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {test} from 'node:test';
import {pathToFileURL} from 'node:url';
import {chartFilterCase} from './pptx-chart-filter-cases.mjs';

const fixtures=resolve(process.argv[2]),out=resolve(process.argv[3]);
const load=path=>import(pathToFileURL(join(tree,'node_modules/@mokrew',path)));
const {createPptxDocumentSession:open}=await load('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const {readOoxmlArchive,writeOoxmlArchive}=await load('document/dist/opc/opc/package.js');
const {validateOoxmlSchema}=await load('document/dist/opc/ooxml/schemaValidation.js');
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const original=join(fixtures,'pptx-07-tables-and-charts.pptx');
const page=doc=>doc.ast().presentation.slides[0];
const chart=doc=>page(doc).elements.find(e=>e.id==='9001');
const target=doc=>({slideId:page(doc).id,shapeId:'9001'});
const field=(doc,name,version)=>chart(doc).chartFields?.find(f=>f.name===name&&f.version===version);
const results=[];
mkdirSync(out,{recursive:true});
function mutate(doc,cmd) {
  const before=doc.ast();
  assert.ok(doc.preflight(cmd).changed);
  assert.strictEqual(doc.ast(),before);
  const result=doc.apply(cmd);
  assert.ok(result.changed);
  const after=doc.ast();
  assert.ok(doc.undo());assert.strictEqual(doc.ast(),before);
  assert.ok(doc.redo());assert.strictEqual(doc.ast(),after);
  return result.changedParts;
}
const ext=(uri,body)=>'<c:ext uri="'+uri+'">'+body+'</c:ext>';
const filter=body=>ext('{02D57815-91ED-43CB-92C2-25804820EDAC}',body);
const office='http://schemas.microsoft.com/office/drawing/';
const ns={c15:'2012/chart',c16:'2014/chart',c16ac:'2014/chart/ac',c16r3:'2017/03/chart',cf:'2015/06/chart'};
const guid=i=>'{872FC621-D356-4EEC-AF10-21C6E60D230'+i+'}';
function addFields(xml) {
  xml=xml.replace('<c:chartSpace ', '<c:chartSpace xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '+
    Object.entries(ns).map(([p,suffix])=>'xmlns:'+p+'="'+office+suffix+'"').join(' ')+' ');
  const extension16=body=>ext('{C3380CC4-5D6E-409C-BE32-E72D297353CC}',body);
  const pt=i=>'<c16:ptentry><c16:ptidx>'+i+'</c16:ptidx><c16:uniqueID val="'+guid(i)+'"/></c16:ptentry>';
  const hidden='<c16:categoryFilterException><c16:uniqueId val="'+guid(2)+'"/>'+
    '<c16:spPr><a:solidFill><a:srgbClr val="113355"/></a:solidFill></c16:spPr>'+
    '<c16:explosion val="15"/><c16:invertIfNegative val="0"/><c16:bubble3D val="1"/>'+
    '<c16:marker><c:symbol val="diamond"/></c16:marker><c16:dLbl><c:idx val="2"/><c:showVal val="1"/></c16:dLbl></c16:categoryFilterException>';
  const fallback='<c15:categoryFilterException><c15:sqref>Sheet1!$A$4</c15:sqref><c15:explosion val="20"/></c15:categoryFilterException>';
  const levels=['Bay','Branch'].map(label=>'<c:lvl><c:pt idx="2"><c:v>'+label+'</c:v></c:pt></c:lvl>').join('');
  xml=xml.replace(/<c:ser>.*?<\/c:ser>/su,ser=>{
    const tx=ser.match(/<c:tx>(.*?)<\/c:tx>/su)[1],cat=ser.match(/<c:cat>(.*?)<\/c:cat>/su)[1];
    return ser.replace('</c:numCache>','<c:extLst>'+ext('urn:format','<cf:formatcode2>0.00 &amp; kg</cf:formatcode2>')+'</c:extLst></c:numCache>')
      .replace('</c:ser>','<c:extLst>'+
        filter('<c15:filteredSeriesTitle><c15:tx>'+tx+'</c15:tx></c15:filteredSeriesTitle>')+
        filter('<c15:filteredCategoryTitle><c15:cat>'+cat+'</c15:cat></c15:filteredCategoryTitle>')+
        filter('<c15:categoryFilterExceptions>'+fallback+'</c15:categoryFilterExceptions>')+
        extension16('<c16:datapointuniqueidmap>'+pt(1)+pt(2)+'</c16:datapointuniqueidmap>')+
        extension16('<c16:categoryFilterExceptions>'+hidden+'</c16:categoryFilterExceptions>')+
        ext('urn:levels','<c16ac:multiLvlStrLit><c:ptCount val="4"/>'+levels+'</c16ac:multiLvlStrLit>')+
        ext('urn:keep','<x:marker xmlns:x="urn:no" val="foreign"/>')+'</c:extLst></c:ser>');
  });
  xml=xml.replace(/(<c:order val="1"\/>.*?<c:cat>)<c:strRef>.*?<c:strCache>(.*?)<\/c:strCache><\/c:strRef>/su,
    '$1<c:strLit>$2<c:extLst>'+ext('{E218EAE0-A670-482B-9A64-EF95B99D9540}','<c15:autoCat val="1"/>')+'</c:extLst></c:strLit>');
  xml=xml.replace(/<c:valAx>.*?<\/c:valAx>/su,axis=>{
    const fmt='<c:numFmt formatCode="General" sourceLinked="1" mc:Ignorable="cf" cf:formatcode2="&quot;A&quot; &amp; B"/>';
    return axis.includes('<c:numFmt ') ? axis.replace(/<c:numFmt [^>]*\/>/u,fmt):axis.replace(/<c:axPos[^>]*\/>/u,'$&'+fmt);
  });
  return xml.replace('</c:chart>','<c:extLst>'+ext('{56B9EC1D-385E-4148-901F-78D8002777C0}',
    '<c16r3:dataDisplayOptions16><c16r3:dispNaAsBlank val="1"/></c16r3:dataDisplayOptions16>')+'</c:extLst></c:chart>');
}
function create() {
  const input=readFileSync(original),doc=open(original,input);
  try {
    mutate(doc,{kind:'presentation.addChart',...target(doc),...chartFilterCase('bar'),
      bounds:{x:400000,y:700000,width:5400000,height:2800000}});
    const part=chart(doc).partPath,entries=readOoxmlArchive(doc.serialize());
    entries.set(part,Buffer.from(addFields(Buffer.from(entries.get(part)).toString())));
    const bytes=writeOoxmlArchive(entries);
    const path=join(out,'extensions.pptx');
    writeFileSync(path,bytes);
    return {path,part,bytes:readFileSync(path),source:sha(input)};
  }finally{doc.close()}
}
function save(doc,log,label,before){
  const chartPart=chart(doc).partPath,source=readOoxmlArchive(before);
  const writes=[];
  for(const archiveMode of ['full','incremental']) {
    const file=label+'-'+archiveMode+'.pptx',path=join(out,file);
    writeFileSync(path,doc.serialize({archiveMode}));
    const bytes=readFileSync(path),entries=readOoxmlArchive(bytes);
    const changed=[...entries.keys()].filter(name=>sha(entries.get(name))!==sha(source.get(name)));
    assert.deepEqual(changed,[chartPart]);
    assert.deepEqual([...entries.keys()].sort(),[...source.keys()].sort());
    const other=open(path,bytes);
    try {
      assert.deepEqual(chart(other).chartFields,chart(doc).chartFields);
      assert.deepEqual(chart(other).series,chart(doc).series);
      const xml=Buffer.from(entries.get(chartPart)).toString();
      assert.match(xml,/val="foreign"/u);
      const schema=validateOoxmlSchema(entries,[{path:chartPart,contentType:'application/xml'}],'transitional');
      assert.equal(schema.checkedParts,1);
      assert.equal(schema.invalidParts,0,JSON.stringify(schema.issues.slice(0,2)));
      writes.push({file,sha256:sha(bytes),part:sha(entries.get(chartPart)),changed});
    }finally{other.close()}
  }
  log.push({label,writes});
  return readFileSync(join(out,writes[0].file));
}
test('filtered titles, category exceptions, point map and locale formats',()=>{
  const seed=create(),log={source:seed.source,seed:sha(seed.bytes),steps:[]};
  const doc=open(seed.path,seed.bytes);
  try {
    const fields=chart(doc).chartFields;
    log.fields=fields;
    assert.equal(field(doc,'filteredSeriesTitle','c15').reference,'Sheet1!$B$1');
    assert.equal(field(doc,'filteredCategoryTitle','c15').reference,'Sheet1!$A$2:$A$5');
    assert.deepEqual(field(doc,'filteredCategoryTitle','c15').levels[0].map(p=>p.value),['A','B','C','D']);
    assert.deepEqual(field(doc,'multiLvlStrLit','c16ac').levels.map(level=>level[0].value),['Bay','Branch']);
    assert.equal(field(doc,'categoryFilterException','c15').pointId,'Sheet1!$A$4');
    assert.equal(field(doc,'dataDisplayOptions16','c16r3').flags.dispNaAsBlank,true);
    assert.equal(field(doc,'formatcode2','format').value,'0.00 & kg');
    assert.equal(field(doc,'@formatcode2','format').value,'"A" & B');
    assert.equal(chart(doc).series[1].sources.categories.autoCat,true);
    for(const [name,value] of Object.entries({marker:'diamond',dLbl:'2',spPr:'113355',explosion:'15',invertIfNegative:'0',bubble3D:'1'})) {
      const current=field(doc,name,'c16');
      assert.equal(current.value,value);
      assert.equal(current.pointId,guid(2));
      assert.equal(fields.find(f=>f.name==='ptentry'&&f.pointId===current.pointId).pointIndex,2);
    }
    const view=doc.preview({view:'pptx-agent-ast',selector:{scope:'chart',...target(doc),seriesIndex:0,limit:64}}).pptx.chart;
    assert.deepEqual(view.chartFields.items,fields.filter(f=>f.seriesIndex!==1));
    const change=(fieldId,extra)=>({kind:'presentation.setChartExtension',...target(doc),fieldId,action:'remove',...extra});
    const prior=doc.ast();
    assert.throws(()=>doc.apply(change('fake')),/Missing/u);
    assert.throws(()=>doc.apply(change(field(doc,'datapointuniqueidmap','c16').id)),/references/u);
    assert.strictEqual(doc.ast(),prior);
    const restore=hiddenSeries=>({kind:'presentation.setChartSeriesFilter',...target(doc),hiddenSeries});
    const series=chart(doc).series;
    let bytes=seed.bytes;
    for(const hidden of [[0],[2],[]]){
      assert.deepEqual(mutate(doc,restore(hidden)),[seed.part]);
      assert.deepEqual(chart(doc).series,series);
      bytes=save(doc,log.steps,'visible-'+(hidden[0]??'all'),bytes);
    }
    for(const [version,name] of [['c15','autoCat'],['c16','marker'],['c16','dLbl'],['c16','spPr'],['c16','explosion'],['c16','invertIfNegative'],['c16','bubble3D'],['c16','ptentry'],['c16ac','multiLvlStrLit'],['c16r3','dataDisplayOptions16']]) {
      const current=field(doc,name,version),before=chart(doc).chartFields;
      assert.deepEqual(mutate(doc,change(current.id)),[seed.part]);
      assert.deepEqual(chart(doc).chartFields,before.filter(item=>item.id!==current.id));
      bytes=save(doc,log.steps,'remove-'+name,bytes);
    }
    for(const name of ['@formatcode2','formatcode2']){
      const current=field(doc,name,'format'),formatCode='[$-804]"< & >" 0.00';
      assert.deepEqual(mutate(doc,change(current.id,{action:'setFormat',formatCode})),[seed.part]);
      assert.equal(field(doc,name,'format').value,formatCode);
      bytes=save(doc,log.steps,'code-'+current.host,bytes);
    }
    results.push(log);
    writeFileSync(join(out,'standard-chart-extensions.json'),JSON.stringify(results,null,2)+'\n');
  }finally{doc.close()}
});

const chart2=doc=>doc.ast().presentation.slides[1].elements.find(s=>s.type==='chart');
const item2=doc=>({slideId:doc.ast().presentation.slides[1].id,shapeId:chart2(doc).id});
const view2=doc=>doc.preview({view:'pptx-agent-ast',selector:{scope:'chart',...item2(doc),seriesIndex:0}}).pptx.chart;
function changedBytes(source,part,mutate) {
  const before=Buffer.from(source.get(part)).toString();
  const after=mutate(before);
  assert.notEqual(after,before,part);
  source.set(part,Buffer.from(after));
}
function saveSecond(label,inputs,doc,changed,check){
  const before=readOoxmlArchive(inputs),writes=[];
  for (const archiveMode of ['full','incremental']) {
    const file=label+'-'+archiveMode+'.pptx',path=join(out,file);
    writeFileSync(path,doc.serialize({archiveMode}));
    const bytes=readFileSync(path),entries=readOoxmlArchive(bytes);
    assert.deepEqual([...entries.keys()].sort(),[...before.keys()].sort());
    assert.deepEqual([...entries.keys()].filter(name=>sha(entries.get(name))!==sha(before.get(name))),[changed]);
    const part=chart2(doc).partPath;
    const schema=validateOoxmlSchema(entries,[{path:part,contentType:'application/xml'}],'transitional');
    assert.equal(schema.checkedParts,1);assert.equal(schema.invalidParts,0,JSON.stringify(schema.issues.slice(0,2)));
    const reopened=open(path,bytes);
    try {
      assert.deepEqual(chart2(reopened).series,chart2(doc).series);
      assert.deepEqual(chart2(reopened).chartAppearance?.series,chart2(doc).chartAppearance?.series);
      check(reopened);
      writes.push({file,sha256:sha(bytes),part:sha(entries.get(part)),changed});
    }finally{reopened.close()}
  }
  return writes;
}

test('point tracking follows local workbook references only when explicitly enabled',()=>{
  const file=join(fixtures,'regressions/pptx-98-native-chart-series-sources.pptx'),input=readFileSync(file);
  const report=[];
  for(const tracking of [true,false,undefined]){
    const entries=readOoxmlArchive(input);
    const workbook='ppt/embeddings/Microsoft_Excel_Sheet1.xlsx';
    const book=readOoxmlArchive(entries.get(workbook));
    changedBytes(book,'xl/worksheets/sheet1.xml',xml=>xml.replace('</sheetData>','<row r="5"><c r="B5" t="n"><v>67</v></c></row></sheetData>').replace('A1:E4','A1:E5'));
    entries.set(workbook,writeOoxmlArchive(book));
    if(tracking!==undefined)changedBytes(entries,'ppt/presProps.xml',xml=>xml.replace('</p:extLst>',
      '<p:ext uri="{FD5EFAAD-0ECE-453E-9831-46B23BE46B34}"><p15:chartTrackingRefBased xmlns:p15="http://schemas.microsoft.com/office/powerpoint/2012/main" val="'+Number(tracking)+'"/></p:ext></p:extLst>'));
    changedBytes(entries,'ppt/charts/chart1.xml',xml=>xml.replace('<c:cat>',
      '<c:dPt><c:idx val="0"/><c:spPr><a:solidFill><a:srgbClr val="557711"/></a:solidFill></c:spPr></c:dPt>'+
      '<c:dPt><c:idx val="2"/><c:spPr><a:solidFill><a:srgbClr val="773355"/></a:solidFill></c:spPr></c:dPt>'+
      '<c:dLbls><c:dLbl><c:idx val="2"/><c:showVal val="1"/></c:dLbl></c:dLbls><c:cat>'));
    const source=writeOoxmlArchive(entries),label='tracking-'+String(tracking),path=join(out,label+'-source.pptx');
    writeFileSync(path,source);
    const doc=open(path,readFileSync(path));
    try{
      const before=doc.ast(),original=chart2(doc),points=original.chartAppearance.series[0];
      assert.deepEqual(Object.keys(points.pointColors),['0','2']);
      const change=sourceRange=>({kind:'presentation.setChartSeriesSource',...item2(doc),seriesIndex:0,sourceRange});
      for(const bad of ["'Review Data'!$D$2:$D$3","'Review Data'!$E$2:$E$4","'[Remote.xlsx]Review Data'!$D$2:$D$4",'#REF!'])
        assert.throws(()=>doc.apply(change(bad)));
      assert.strictEqual(doc.ast(),before);
      const formula="'Review Data'!$B$3:$B$5";
      assert.deepEqual(mutate(doc,change(formula)),[original.partPath]);
      function check(other){
        assert.equal(view2(other).trackingRefBased,tracking);
        const shape=chart2(other),appearance=shape.chartAppearance.series[0],series=shape.series[0];
        assert.deepEqual(series.values,[39,52,67]);
        assert.equal(series.valueFormula,formula);
        assert.equal(series.sources.values.formula,formula);
        assert.deepEqual(series.sources.values.cache.levels[0].map(point=>Number(point.value)),[39,52,67]);
        assert.deepEqual(appearance.pointColors,tracking ? {'1':points.pointColors[2]} : points.pointColors);
        assert.deepEqual(appearance.points.map(point=>point.index),[tracking ? 1:2]);
        assert.deepEqual(shape.series[1],original.series[1]);
        assert.equal(shape.sourceWorkbook.partPath,workbook);
      }
      check(doc);
      const writes=saveSecond(label,source,doc,original.partPath,check);
      report.push({label,original:sha(input),source:sha(source),workbook:sha(entries.get(workbook)),before:points,
        after:chart2(doc).chartAppearance.series[0],formula,values:chart2(doc).series[0].values,writes});
    }finally{doc.close()}
  }
  writeFileSync(join(out,'standard-chart-tracking.json'),JSON.stringify(report,null,2)+'\n');
});

test('named series, axis and label style references and a themed color cycle',async()=>{
  const {createCanvas}=await import('@napi-rs/canvas');
  const {paintOfficeChart}=await load('document/dist/drawing/office-chart.js');
  const fixture=join(fixtures,'comparison-79-chart-source-preserved.pptx'),input=readFileSync(fixture);
  const report=[];
  for(const derived of [false,true]) {
    const entries=readOoxmlArchive(input);
    if(derived){
      changedBytes(entries,'ppt/slides/charts/survey-colors.xml',xml=>xml.replace(/<a:srgbClr .*?<\/cs:colorStyle>/su,'<a:schemeClr val="accent4"/></cs:colorStyle>'));
      changedBytes(entries,'ppt/slides/charts/chart1.xml',xml=>xml.replace(/<c:ser>.*?<\/c:ser>/gsu,
        ser=>ser.replace(/<c:spPr>.*?<\/c:spPr>/gsu,'')));
    }
    const source=derived?writeOoxmlArchive(entries):input,label=derived?'palette-scheme':'palette-original';
    const path=join(out,label+'-source.pptx');
    writeFileSync(path,source);
    const doc=open(path,readFileSync(path));
    try{
      function check(other) {
        const shape=chart2(other),agent=view2(other);
        assert.deepEqual(agent.stylePart,shape.stylePart);
        assert.deepEqual(agent.colorStyle,shape.colorStyle);
        for(const role of ['valueAxis','categoryAxis','seriesAxis','dataLabel','dataPoint','dataPointLine']){
          const refs=shape.stylePart.roles.find(r=>r.role===role).refs;
          assert.deepEqual(refs.map(r=>r.ref),['lnRef','fillRef','effectRef','fontRef']);
          assert.equal(refs[3].index,'minor');
          assert.equal(refs[3].value,'phClr');
        }
        assert.equal(shape.colorStyle.method,'cycle');
        const render=accent4=>{
          const c=createCanvas(640,320),ctx=c.getContext('2d'),draw=[],scene=[];
          for(const method of ['fill','fillRect']){
            const native=ctx[method];
            ctx[method]=function(...args){draw.push(ctx.fillStyle.toLowerCase());return native.apply(ctx,args)};
          }
          paintOfficeChart(ctx,shape,{accent4},scene);
          assert.ok(scene.length>6);
          if(derived)assert.ok(draw.filter(x=>x===accent4).length>=6,JSON.stringify(draw));
          else for(const color of ['#17685f','#e7bd80'])assert.ok(draw.includes(color));
          return sha(c.toBuffer('image/png'));
        };
        const images=['#117755','#b344aa'].map(render);
        if(derived)assert.notEqual(...images);
        return images;
      }
      const shape=chart2(doc),images=check(doc);
      const changed=doc.ast().presentation.slides[1].partPath;
      mutate(doc,{kind:'presentation.setShapeName',...item2(doc),name:'Chart style audit'});
      const writes=saveSecond(label,source,doc,changed,other=>assert.deepEqual(check(other),images));
      report.push({label,source:sha(source),roles:shape.stylePart.roles,palette:shape.colorStyle,images,writes});
    }finally{doc.close()}
  }
  writeFileSync(join(out,'standard-chart-style.json'),JSON.stringify(report,null,2)+'\n');
});
