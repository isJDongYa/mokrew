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
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
import {chartPart} from './docx-chart-axis-cases.mjs';

const chart15='http://schemas.microsoft.com/office/drawing/2012/chart';
const chart16='http://schemas.microsoft.com/office/drawing/2014/chart';
const chart16r2='http://schemas.microsoft.com/office/drawing/2015/06/chart';
const chart16r3='http://schemas.microsoft.com/office/drawing/2017/03/chart';
const filter='{02D57815-91ED-43CB-92C2-25804820EDAC}';
const ext=(data,uri=filter)=>'<c:ext uri="'+uri+'">'+data+'</c:ext>';
const uid=i=>'{45772FC2-9D21-4B59-B7F1-07F853A41F0'+i+'}';
const point=(i,id=i)=>'<c16:ptentry><c16:ptidx>'+i+'</c16:ptidx><c16:uniqueID val="'+uid(id)+'"/></c16:ptentry>';
const mark=(p,name,body)=>'<'+p+':'+name+'>'+body+'</'+p+':'+name+'>';
const pointMap=(collision=false)=>ext(mark('c16','datapointuniqueidmap',point(2)+point(1)+point(0,collision?1:0)));
const pointProperty=(p,kind)=>{
  const visual=mark(p,'spPr','<a:solidFill><a:srgbClr val="367998"/></a:solidFill>');
  const item=kind==='bubble'?'<'+p+':bubble3D val="1"/>':kind==='pie'?'<'+p+':explosion val="22"/>':
    kind==='line'?mark(p,'marker','<c:symbol val="square"/><c:size val="9"/>'):'<'+p+':invertIfNegative val="0"/>';
  const label=mark(p,'dLbl','<c:idx val="1"/><c:showVal val="1"/>');
  return visual+item+label;
};
function missing(xml){
  const old=xml;
  xml=xml.replace('<c:pt idx="1"><c:v>Batch 32</c:v></c:pt>','').replace('<c:pt idx="1"><c:v>39</c:v></c:pt>','');
  assert.notEqual(xml,old);return xml;
}
export function pointCase(source,kind='bar',version='c16',mode='normal'){
  const entries=unzipSync(source);
  let xml=strFromU8(entries[chartPart]).replaceAll('-2068027336','11').replaceAll('-2113994440','22')
    .replace('<c:chartSpace ','<c:chartSpace xmlns:c15="'+chart15+'" xmlns:c16="'+chart16+'" xmlns:fc="'+chart16r2+
      '" xmlns:dd="'+chart16r3+'" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="fc" ');
  const series=xml.match(/<c:ser>.*?<\/c:ser>/gsu);assert.equal(series.length,2);
  let [first,second]=series;
  const fallback='<c:dPt><c:idx val="2"/><c:spPr><a:solidFill><a:srgbClr val="916673"/></a:solidFill></c:spPr></c:dPt>';
  first=first.replace('</c:tx>','</c:tx>'+fallback);
  const plot=xml.match(/<c:barChart>.*?<\/c:barChart>/su)[0];
  const convert=ser=>{
    if(kind!=='bubble')return ser;
    const num=ser.match(/<c:val>(.*?)<\/c:val>/su)[1];
    return ser.replace(/<c:cat>.*?<\/c:val>/su,'<c:xVal>'+num+'</c:xVal><c:yVal>'+num+'</c:yVal><c:bubbleSize>'+num+'</c:bubbleSize>');
  };
  const prefix=version;
  const id=prefix==='c15'?mark(prefix,'sqref',"'Review Data'!$B$3"):'<c16:uniqueId val="'+uid(1)+'"/>';
  const exception=mark(prefix,'categoryFilterExceptions',mark(prefix,'categoryFilterException',id+pointProperty(prefix,kind)));
  const side=ext('<c15:unrelated>keep</c15:unrelated>','urn:example:extra');
  const extras=(prefix==='c16'?pointMap(mode==='ambiguous'):'')+ext(exception)+side;
  const axes=plot.match(/<c:axId [^>]+\/><c:axId [^>]+\/>/u)[0];
  const settings=kind==='bar'?'<c:barDir val="col"/><c:grouping val="clustered"/>':kind==='line'?'<c:grouping val="standard"/>':'';
  const fill=mode==='pie-series'
    ? second+'<c:extLst>'+ext(mark('c15','filteredPieSeries',first.replaceAll('c:ser>','c15:ser>')))+side+'</c:extLst>'
    : convert(kind==='bubble'?first:missing(first)).replace('</c:ser>','<c:extLst>'+extras+'</c:extLst></c:ser>')+convert(second);
  const next=mark('c',kind+'Chart',settings+fill+(kind==='pie'?'':axes));
  xml=xml.replace(plot,()=>next);
  if(kind==='pie')xml=xml.replace(/<c:catAx>.*?<\/c:valAx>/su,'');
  if(kind==='bubble')xml=xml.replaceAll('c:catAx','c:valAx').replace(/<c:valAx>.*?<\/c:valAx>/su,
    '<c:valAx><c:axId val="11"/><c:scaling/><c:axPos val="b"/><c:crossAx val="22"/></c:valAx>');
  if(mode==='codes')xml=xml.replace('<c:numFmt formatCode="0"', '<c:numFmt fc:formatcode2="[$-804]0.00&amp;_x005F_x0041_" formatCode="0"')
    .replace('</c:formatCode>','</c:formatCode><fc:formatcode2>[$-409]0.0&amp;_x0041_</fc:formatcode2>')
    .replace('</c:chart>','<c:extLst>'+ext('<dd:dataDisplayOptions16><dd:dispNaAsBlank val="1"/></dd:dataDisplayOptions16>',
      '{56B9EC1D-385E-4148-901F-78D8002777C0}')+'</c:extLst></c:chart>');
  if(mode==='levels'){
    const entries='<c:ptCount val="3"/><c:pt idx="0"><c:v>Batch 31</c:v></c:pt><c:pt idx="2"><c:v>Batch 33</c:v></c:pt>';
    const names=entries.slice(entries.indexOf('<c:pt idx='));
    xml=xml.replace(/<c:cat>.*?<\/c:cat>/su,'<c:cat><mc:AlternateContent xmlns:ac="'+chart16+'/ac">'+
      '<mc:Choice Requires="ac"><ac:multiLvlStrLit><c:ptCount val="3"/><c:lvl>'+names+'</c:lvl><c:lvl>'+
      '<c:pt idx="0"><c:v>North</c:v></c:pt><c:pt idx="2"><c:v>South</c:v></c:pt></c:lvl></ac:multiLvlStrLit></mc:Choice>'+
      '<mc:Fallback><c:strLit>'+entries+'</c:strLit></mc:Fallback></mc:AlternateContent></c:cat>');
  }
  entries[chartPart]=strToU8(xml);
  return zipSync(entries);
}
