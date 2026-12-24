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
import {strFromU8,strToU8,zipSync,unzipSync} from 'fflate';
import {trackedChart} from './docx-chart-tracking-fixture.mjs';

const prefix='word/charts/';
export const style=prefix+'station-style.xml',colors=prefix+'station-colors.xml',theme=prefix+'station-theme.xml';
export const relations=prefix+'_rels/inspection-pressure.xml.rels';
const a='http://schemas.openxmlformats.org/drawingml/2006/main';
const cs='http://schemas.microsoft.com/office/drawing/2012/chartStyle';
const wordRel='http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
const chartRel='http://schemas.microsoft.com/office/2012/relationships/';
const types='[Content_Types].xml';

export function styledChart(bytes,{badMime=false,duplicate=false,external=false}={}){
  const parts=unzipSync(bytes);
  const change=(part,from,to)=>{parts[part]=strToU8(strFromU8(parts[part]).replace(from,to))};
  const add=(part,root,mime,rel,id,xml)=>{
    const link=(id,mode)=>'<Relationship Id="'+id+'" Type="'+rel+'" Target="'+part.slice(prefix.length)+'"'+mode+'/>';
    const mode=external&&part===style?' TargetMode="External"':'';
    change(relations,'</Relationships>',link(id,mode)+(duplicate&&part===style?link(id+'2',''):'')+'</Relationships>');
    change(types,'</Types>','<Override PartName="/'+part+'" ContentType="'+(badMime&&part===style?'application/xml':mime)+'"/></Types>');
    parts[part]=strToU8('<'+root+' xmlns:a="'+a+'" xmlns:cs="'+cs+'"'+xml+'</'+root+'>');
  };
  const rgb=hex=>'<a:srgbClr val="'+hex+'"/>';
  const styleColor='<cs:styleClr val="auto"/>';
  const text={valueAxis:'5B2777',categoryAxis:'14589D',dataLabel:'AB135B',title:'793628'};
  const role=name=>'<cs:'+name+'><cs:lnRef idx="1">'+(name==='dataPointLine'?rgb('9B5E26'):styleColor)+
    '</cs:lnRef><cs:fillRef idx="1">'+styleColor+'</cs:fillRef><cs:effectRef idx="0"/><cs:fontRef idx="minor">'+
    rgb(text[name]??'444444')+'</cs:fontRef></cs:'+name+'>';
  const roles=('axisTitle categoryAxis chartArea dataLabel dataPoint dataPoint3D dataPointLine dataPointMarker dataPointWireframe '+
    'dataTable downBar dropLine errorBar floor gridlineMajor gridlineMinor hiLoLine leaderLine legend plotArea plotArea3D seriesAxis '+
    'seriesLine title trendline trendlineLabel upBar valueAxis wall').split(' ');
  add(style,'cs:chartStyle','application/vnd.ms-office.chartstyle+xml',chartRel+'chartStyle','roles',
    ' id="574">'+roles.map(role).join(''));
  add(colors,'cs:colorStyle','application/vnd.ms-office.chartcolorstyle+xml',chartRel+'chartColorStyle','cycle',
    ' id="623" meth="cycle"><a:schemeClr val="accent1"/><cs:variation/><cs:variation><a:shade val="50000"/></cs:variation>');
  const slots=['dk1','lt1','dk2','lt2','accent1','accent2','accent3','accent4','accent5','accent6','hlink','folHlink'];
  add(theme,'a:themeOverride','application/vnd.openxmlformats-officedocument.themeOverride+xml',wordRel+'themeOverride','theme',
    '><a:clrScheme name="Station">'+slots.map(slot=>'<a:'+slot+'>'+rgb(slot==='accent1'?'3CA474':'585858')+'</a:'+slot+'>').join('')+'</a:clrScheme>');
  const second=strFromU8(parts[trackedChart]).match(/<c:ser>[\s\S]*?<\/c:ser>/gu)[1];
  const third=second.replace('<c:idx val="1"/>','<c:idx val="2"/>').replace('<c:order val="1"/>','<c:order val="2"/>')
    .replaceAll('$C$',() => '$D$').replace('Release floor','Corrected')
    .replace('<c:v>35</c:v>','<c:v>46</c:v>').replace('<c:v>35</c:v>','<c:v>47</c:v>').replace('<c:v>35</c:v>','<c:v>58</c:v>');
  change(trackedChart,second,()=>second+third);
  change(trackedChart,'<c:cat>','<c:dPt><c:idx val="0"/><c:spPr><a:solidFill>'+rgb('9D269A')+'</a:solidFill></c:spPr></c:dPt><c:cat>');
  return zipSync(parts);
}

// D069 supplies the authored category/value ranges and workbook. Retain its
// first series and point override when isolating the one-series color rule.
export function pointPaletteChart(bytes,{flag='<c:varyColors val="1"/>',multiple=false,cycle=true}={}){
  const parts=unzipSync(styledChart(bytes));
  let count=0;
  const plot=strFromU8(parts[trackedChart]).replace(/<c:ser>[\s\S]*?<\/c:ser>/gu,series=>
    ++count===1||multiple?series:'').replace('<c:ser>',flag+'<c:ser>');
  if(count!==3)throw new Error('Expected three chart series before isolating points');
  parts[trackedChart]=strToU8(plot);
  if(!cycle){
    parts[relations]=strToU8(strFromU8(parts[relations]).replace(/<Relationship Id="cycle"[^>]*\/>/u,''));
    parts[types]=strToU8(strFromU8(parts[types]).replace('<Override PartName="/'+colors+'" ContentType="application/vnd.ms-office.chartcolorstyle+xml"/>',''));
    delete parts[colors];
  }
  return zipSync(parts);
}
