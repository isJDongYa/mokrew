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
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync,strToU8} from 'fflate';
import {open,act,roundtrip,edit,nodes,at,attr,tree,sha,record,pack,sample,out} from './fixture.mjs';
const base=sample('docx-45-pressure-trends-during-drawdown.docx');
const chart='word/charts/inspection-pressure.xml';
const sheet='word/embeddings/Microsoft_Excel_Sheet1.xlsx';
const c='http://schemas.openxmlformats.org/drawingml/2006/chart',c15='http://schemas.microsoft.com/office/drawing/2012/chart';
const filter='{02D57815-91ED-43cb-92C2-25804820EDAC}';
const parts=unzipSync(base),workbook=sha(parts[sheet]);
const rows=[];
const extension=(tag,body,uri=filter)=>'<c:ext uri="'+uri+'"><c15:'+tag+'>'+body+'</c15:'+tag+'></c:ext>';
const extList=body=>'<c:extLst>'+body+'</c:extLst>';
const ref=col=>"'Review Data'!$"+col+'$2:$'+col+'$4';
const seriesData=[['B','Measured',[42,39,52]],['C','Release floor',[35,35,35]]];
const labels=['Batch 31','Batch 32','Batch 33'];
const scopes=['fullRef','levelRef','formulaRef'];
const host=kind=>'filtered'+kind[0].toUpperCase()+kind.slice(1)+'Series';
const xys=kind=>kind==='scatter'||kind==='bubble';
function data(kind,reference,values,extra=''){
 const pts=values.map((v,k)=>'<c:pt idx="'+k+'"><c:v>'+v+'</c:v></c:pt>').join('');
 return '<c:'+kind+'Ref><c:f>'+reference+'</c:f><c:'+kind+'Cache><c:ptCount val="'+values.length+'"/>'+
    pts+'</c:'+kind+'Cache>'+extra+'</c:'+kind+'Ref>';
}
function series(kind,index,mode){
 const hidden=mode==='series',pre=hidden?'c15':'c';
 const [col,name,values]=seriesData[index];
 const tx=data('str',"'Review Data'!$"+col+'$1',[name]);
 const cats=data('str',ref('A'),labels);
 const refs=hidden?extList(scopes.map(key=>extension(key,'<c15:sqref>'+ref(col)+'</c15:sqref>')).join('')):'';
 const numbers=data('num',ref(col),values,refs);
 let s='<c:idx val="'+index+'"/><c:order val="'+index+'"/>';
 if(mode!=='title')s+='<c:tx>'+tx+'</c:tx>';
 if(xys(kind)){
   s+='<c:xVal>'+data('num',ref('C'),seriesData[1][2])+'</c:xVal><c:yVal>'+numbers+'</c:yVal>';
   if(kind==='bubble')s+='<c:bubbleSize>'+data('num',ref('B'),seriesData[0][2])+'</c:bubbleSize>';
 } else {
   if(mode!=='categories')s+='<c:cat>'+cats+'</c:cat>';
   s+='<c:val>'+numbers+'</c:val>';
 }
 if(mode==='title')s+=extList(extension('filteredSeriesTitle','<c15:tx>'+tx+'</c15:tx>'));
 if(mode==='categories')s+=extList(extension('filteredCategoryTitle','<c15:cat>'+cats+'</c15:cat>'));
 return '<'+pre+':ser>'+s+'</'+pre+':ser>';
}
function input(kind,mode='series'){
 const plot=kind+'Chart';
 const options={bar:'<c:barDir val="col"/>',line:'<c:grouping val="standard"/>',scatter:'<c:scatterStyle val="line"/>',
  radar:'<c:radarStyle val="standard"/>',area:'<c:grouping val="standard"/>'};
 const heading=options[kind]??'';
 const axis=(type,id,other,pos)=>'<c:'+type+'Ax><c:axId val="'+id+'"/><c:scaling/><c:axPos val="'+pos+'"/><c:crossAx val="'+other+'"/></c:'+type+'Ax>';
 const axes=kind==='pie'?'':axis(xys(kind)?'val':'cat',11,22,'b')+axis('val',22,11,'l')+(kind==='surface'?axis('ser',33,11,'r'):'');
 const ids=kind==='pie'?'':'<c:axId val="11"/><c:axId val="22"/>'+(kind==='surface'?'<c:axId val="33"/>':'');
 const saved=extension('other','<c15:stillHere/>','urn:example:keep');
 const ext=mode==='series'?extension(host(kind),series(kind,0,mode)):'';
 const content=heading+(mode==='series'?'':series(kind,0,mode))+series(kind,1)+ids+extList(ext+saved);
 const xml='<c:chartSpace xmlns:c="'+c+'" xmlns:c15="'+c15+'" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'+
  '<c:chart><c:plotArea><c:'+plot+'>'+content+'</c:'+plot+'>'+axes+'</c:plotArea></c:chart><c:externalData r:id="rId1"/></c:chartSpace>';
 return pack({...parts,[chart]:strToU8(xml)});
}
const graph=ast=>ast.word.blocks.flatMap(b=>b.runs??[]).map(r=>r.image).find(img=>img?.drawingId==='11').chart.plots[0];
const summary=(series,kind)=>[series.index,series.order,series.name,series.nameFormula,xys(kind)?series.yFormula:series.valueFormula,
 xys(kind)?series.yValues:series.values];
const expected=seriesData.map(([col,title,data],i)=>[i,i,title,"'Review Data'!$"+col+'$1',ref(col),data]);
const cmd=(kind,index=0)=>({kind:'word.updateChart',drawingId:'11',restoreFilter:{plotIndex:0,index,kind}});
const validate=async bytes=>{
 const s=open('schema.docx',bytes);
 try{
   const report=await s.validateSchema(undefined,chart);
   assert.equal(report.checkedParts,1);
   assert.equal(report.issueCount,0,JSON.stringify(report.issues.slice(0,2)));
 }finally{s.close()}
};
function refuse(s,command){
 const prior=s.ast(),state=s.state();
 assert.throws(()=>s.apply(command),/filter|series|caption|separately|order|chart/u);
 assert.strictEqual(s.ast(),prior);assert.deepEqual(s.state(),state);
}
for(const kind of ['bar','line','area','scatter','bubble','radar','pie','surface']){
 if(process.env.MOKREW_DOCX_CASE&&process.env.MOKREW_DOCX_CASE!==kind)continue;
 for(const mode of kind==='bar'?['series','title','categories']:['series']){
   const sampleName=kind+'-'+mode;
   const src=input(kind,mode);
   await validate(src);
   const negative=edit(src,chart,n=>{
     const ext=nodes(n,'ext',c).find(e=>nodes(e,mode==='series'?host(kind):mode==='title'?'filteredSeriesTitle':'filteredCategoryTitle',c15).length);
     attr(ext,'uri').value='urn:example:wrong';
   });
   const invalid=open('wrong.docx',negative);
   try{refuse(invalid,cmd(mode))}finally{invalid.close()}
   const result=roundtrip(sampleName,src,s=>{
      const chartBefore=graph(s.ast()),agent=s.read({scope:'charts',id:'11',limit:5}).word.chart;
      assert.equal(agent.seriesCount,mode==='series'?1:2);
      const control=summary(chartBefore.series.at(-1),kind);
      assert.deepEqual(control,expected[1]);
      let hidden;
      if(mode==='series'){
        const data=chartBefore.filteredSeries[0];
        hidden=summary(data,kind);assert.deepEqual(hidden,expected[0]);
        assert.deepEqual(data.filterReferences[xys(kind)?'y':'values'],Object.fromEntries(scopes.map(k=>[k,ref('B')])));
        assert.equal(agent.filteredSeries.total,1);
      }else if(mode==='title'){
        const d=chartBefore.series[0];assert.equal(d.name,undefined);
        hidden=d.filteredTitle;assert.deepEqual(hidden,{name:'Measured',formula:expected[0][3]});
      }else{
        const d=chartBefore.series[0];assert.deepEqual(d.categories,[]);
        hidden=d.filteredCategories;assert.deepEqual(hidden.values,labels);assert.equal(hidden.formula,ref('A'));
      }
      refuse(s,cmd(mode,1));refuse(s,{...cmd(mode),title:'Unrelated'});
      act(s,cmd(mode));refuse(s,cmd(mode));
      assert.equal(s.read({scope:'charts',id:'11',limit:5}).word.chart.filteredSeries,undefined);
      return {negative:sha(negative),visible:control,hidden,restored:mode};
   },(ast,bytes,saved)=>{
      const p=graph(ast);
      assert.equal(p.filteredSeries,undefined);
      const series=p.series.map(s=>summary(s,kind));assert.deepEqual(series,expected);
      const n=tree(ast,chart);
      assert.equal(nodes(n,'stillHere',c15).length,1);
      if(!xys(kind))assert.deepEqual(p.series.map(t=>t.categories),[labels,labels]);
      if(mode==='series'){
        const field=xys(kind)?'y':'values';
        assert.deepEqual(p.series[0].filterReferences[field],Object.fromEntries(scopes.map(k=>[k,ref('B')])));
        assert.equal(p.series[1].filterReferences,undefined);
      }
      assert.equal(nodes(n,'ser',c15).length,0);assert.equal(nodes(n,'ser',c).length,2);
      if(saved)assert.equal(sha(unzipSync(bytes)[sheet]),workbook);
      return {series,workbook,refs:p.series[0].filterReferences,plot:p.type};
   });
   for(const which of ['incremental','full'])await validate(readFileSync(join(out,sampleName+'-'+which+'.docx')));
   rows.push(result);console.log(sampleName);
 }
}
record('filtered-'+(process.env.MOKREW_DOCX_CASE??'all'),rows);
