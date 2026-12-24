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
import { installed } from '../../document-check.mjs';
// No browser or window is opened. Supply the final UI canvas from the same
// installed raster backend used by the DOCX vector-icon suite.
import assert from 'node:assert/strict';
import {writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync,strToU8,strFromU8} from 'fflate';
import {createCanvas} from '@napi-rs/canvas';
const { renderWordChart } = await installed('growth.document.docx/dist/ui/word-chart.js');
import {open,act,append,roundtrip,main,tree,sha,record,sample,out,pack,nodes,attr,exact} from './fixture.mjs';
const file='docx-45-pressure-trends-during-drawdown.docx',source=sample(file),base=unzipSync(source);
const classic='word/charts/inspection-pressure.xml',expanded='word/charts/alternate-data.xml',rels='word/_rels/document.xml.rels';
const cx='http://schemas.microsoft.com/office/drawing/2014/chartex',rt='http://schemas.microsoft.com/office/2014/relationships/chartEx';
const mime='application/vnd.ms-office.chartex+xml';
const mc='http://schemas.openxmlformats.org/markup-compatibility/2006';
const orig=strFromU8(base[main]),classicChart=orig.match(/<w:drawing>[\s\S]*?<\/w:drawing>/u)[0];
const title=text=>'<cx:tx><cx:txData><cx:v>'+text+'</cx:v></cx:txData></cx:tx>';
const dimension=(type,data)=>'<cx:'+type+'Dim type="'+(type==='str'?'cat':'val')+'"><cx:lvl ptCount="3">'+
 data.map((v,i)=>v===null?'':'<cx:pt idx="'+i+'">'+v+'</cx:pt>').reverse().join('')+'</cx:lvl></cx:'+type+'Dim>';
const dataset=(id,vs)=>'<cx:data id="'+id+'">'+dimension('str',['One','Two','Three'])+dimension('num',vs)+'</cx:data>';
function specimen(which){
 let extended='<cx:chartData>'+dataset('11',[100,200,300])+dataset('52',[7,null,9])+'</cx:chartData>'+
  '<cx:chart><cx:title>'+title('Local chart')+'</cx:title><cx:plotArea><cx:plotAreaRegion>'+
  '<cx:series layoutId="'+(which==='waterfall'?'waterfall':'clusteredColumn')+'">'+title('Delta')+
  '<cx:dataId val="'+(which==='missing'?'99':'52')+'"/>'+(which==='special'?'<cx:layoutPr><cx:aggregation/></cx:layoutPr>':'')+
  '</cx:series></cx:plotAreaRegion></cx:plotArea></cx:chart>';
 if(which==='formula') extended=extended.replaceAll('<cx:numDim type="val">','<cx:numDim type="val"><cx:f>Sheet1!B1:B3</cx:f>');
 if(which==='duplicate') extended=extended.replaceAll('idx="2"','idx="0"');
 if(which==='external') extended=extended.replace('<cx:chartData>','<cx:chartData><cx:externalData xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="pending"/>');
 const primary=classicChart.replace(/<a:graphicData[\s\S]*?<\/a:graphicData>/u,
   '<a:graphicData uri="'+(which==='host'?'urn:foreign':cx)+'"><cx:chart r:id="chosen"/></a:graphicData>');
 const choices='<mc:AlternateContent><mc:Choice Requires="cx">'+primary+'</mc:Choice><mc:Fallback>'+classicChart+'</mc:Fallback></mc:AlternateContent>';
 const doc=orig.replace('<w:document ','<w:document xmlns:cx="'+cx+'" xmlns:mc="'+mc+'" ').replace(classicChart,()=>choices);
 const types=strFromU8(base['[Content_Types].xml']).replace('</Types>','<Override PartName="/'+expanded+'" ContentType="'+
   (which==='mime'?'application/xml':mime)+'"/></Types>');
 const relations=strFromU8(base[rels]).replace('</Relationships>','<Relationship Id="chosen" Type="'+
   (which==='relationship'?'urn:wrong':rt)+'" Target="charts/alternate-data.xml"/></Relationships>');
 const root=which==='root'?'hidden':'chartSpace';
 const content='<cx:'+root+' xmlns:cx="'+cx+'">'+extended+'</cx:'+root+'>';
 return pack({...base,[main]:strToU8(doc),[expanded]:strToU8(content),[rels]:strToU8(relations),'[Content_Types].xml':strToU8(types)});
}
const get=ast=>ast.word.blocks.flatMap(b=>b.runs??[]).map(r=>r.image).filter(img=>img?.drawingKind==='chart');
function render(name,image){
 const prior=globalThis.document;
 let surface;
 try{
   globalThis.document={createElement(tag){
    const canvas=tag==='canvas'?createCanvas(640,320):{};
    if(tag==='canvas') surface=canvas;
    const attributes=new Map();
    return Object.assign(canvas,{tag,children:[],dataset:{},style:{},append(...kids){this.children.push(...kids)},
      setAttribute(k,v){attributes.set(k,v)},getAttribute(k){return attributes.get(k)}});
   }};
   const frame=renderWordChart(image,'unsupported');
   const img=frame.children[0];assert.equal(img.tag,'img');
   const png=Buffer.from(img.src.split(',')[1],'base64');assert.ok(png.length>2048);
   if(image.chart.format==='chartex') {
    const pixel=(x,y)=>Array.from(surface.getContext('2d').getImageData(x,y,1,1).data);
    // Original sample raster is 640 x 320, 3 categories and a missing middle.
    assert.equal(surface.width,640);assert.equal(surface.height,320);
    const first=pixel(150,180),blank=pixel(337,180),last=pixel(523,180);
    assert.deepEqual(first,last);assert.notDeepEqual(blank,last);
    assert.deepEqual(pixel(150,70),blank);assert.deepEqual(pixel(523,70),last);
   }
   writeFileSync(join(out,name+'.png'),png);return sha(png);
 }finally{if(prior===undefined)delete globalThis.document;else globalThis.document=prior}
}
const original=open('old.docx',source);
const fallback=render('classic',get(original.ast())[0]);original.close();
const rows=[];
for(const which of ['good','host','relationship','root','mime','missing','waterfall','special','formula','duplicate','external']){
 const bytes=specimen(which),primary=which==='good', editFallback=which==='waterfall';
 const check=(ast,edited=false)=>{
   const branches=ast.word.compatibility.alternateContent;
   assert.equal(branches[0].selected,primary?0:'fallback');
   const items=get(ast);assert.equal(items.length,1);
   const [img]=items;
   assert.equal(img.drawingId,'11');
   assert.equal(img.partPath,primary?expanded:classic);
   assert.equal(img.relationshipId,primary?'chosen':'inspection');
   assert.equal(img.chart.format,primary?'chartex':'classic');
   const result={format:img.chart.format,part:img.partPath,title:img.chart.title,chosen:branches[0].selected};
   if(primary){
    const data=img.chart.plots[0].series[0];
    assert.equal(data.dataId,'52');assert.equal(img.chart.title,edited?'After':'Local chart');
    assert.deepEqual(data.categories,['One','Two','Three']);assert.deepEqual(data.values,[7,9]);
    assert.deepEqual(data.valueIndexes,[0,2]);assert.equal(data.valuePointCount,3);
    result.cache=[data.categories,data.values,data.valueIndexes];
   }
   const png=render('chartex-'+which+(edited?'-edited':''),img);
   if(edited) assert.equal(img.chart.title,'After');
   if(primary || edited)assert.notEqual(png,fallback);else assert.equal(png,fallback);
   return {...result,png};
 };
 const smoke=process.env.MOKREW_DOCX_CASE==='read';
 if(smoke){
  const s=open(which+'.docx',bytes);
  try { console.log(which,check(s.ast()).format) }finally{s.close()}
  continue;
 }
 const original=unzipSync(bytes);
 const witness=primary?classic:expanded;
 let digest;
 rows.push(roundtrip('chartex-'+which,bytes,s=>{
  const before=check(s.ast());
  digest=sha(JSON.stringify(nodes(tree(s.ast()),'chart').map(exact)));
  if(primary){
    const data=s.read({scope:'charts',id:'11',plotIndex:0,seriesIndex:0,limit:3}).word;
    assert.deepEqual(data.items.map(t=>[t.category,t.value]),[['One',7],['Two',undefined],['Three',9]]);
    assert.deepEqual(data.items.map(t=>t.categoryLevels[0]),['One','Two','Three']);
    act(s,{kind:'word.updateChart',drawingId:'11',title:'After'});
  } else if(editFallback) {
    act(s,{kind:'word.updateChart',drawingId:'11',title:'After'});
  } else {
    append(s);
  }
  return {source:sha(source),before,fallback,branch:digest,unchanged:sha(original[witness])};
 },(ast,data,saved)=>{
  assert.equal(sha(JSON.stringify(nodes(tree(ast),'chart').map(exact))),digest);
  if(saved){
    const zip=unzipSync(data);
    assert.deepEqual(zip[witness],original[witness]);
    assert.deepEqual(zip[rels],original[rels]);
    if(primary) assert.notEqual(sha(zip[expanded]),sha(original[expanded]));
    if(editFallback) assert.notEqual(sha(zip[classic]),sha(original[classic]));
  }
  return check(ast,primary||editFallback);
 }));
}
if(rows.length)record('chartex',rows);
