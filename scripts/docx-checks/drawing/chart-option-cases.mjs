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
const code=n=>'GC-'+String(n).padStart(3,'0');
const element=(tag,body='')=>'<c:'+tag+'>'+body+'</c:'+tag+'>';
const val=(tag,v)=>'<c:'+tag+(v===undefined?'':' val="'+v+'"')+'/>';
const insert=(xml,before,add)=>{assert.ok(xml.includes(before),before);return xml.replace(before,()=>add+before)};
const replace=(xml,part,text)=>{assert.ok(xml.includes(part),part);return xml.replace(part,()=>text)};
const match=(xml,re)=>{const x=xml.match(re)?.[0];assert.ok(x,String(re));return x};
const firstId='2226939960',secondId='2180972856',thirdId='708';
const axes=val('axId',firstId)+val('axId',secondId);
const depthAxis=element('serAx',val('axId',thirdId)+'<c:scaling/>'+val('axPos','r')+val('crossAx',firstId));
const primary=val('idx',0)+val('order',0);
const sampleP=element('ser',primary+element('tx',element('v','Measured')));
const formatLine=rgb=>'<c:spPr><a:ln><a:solidFill><a:srgbClr val="'+rgb+'"/></a:solidFill></a:ln></c:spPr>';
const clean=v=>typeof v==='boolean'?Number(v):v;
export function chartOptionCases(source,family){
  const out=[];
  const oldArea=match(source,/<c:plotArea>.*?<\/c:plotArea>/su);
  const oldBar=match(oldArea,/<c:barChart>.*?<\/c:barChart>/su);
  const [a,b]=[match(oldArea,/<c:catAx>.*?<\/c:catAx>/su),match(oldArea,/<c:valAx>.*?<\/c:valAx>/su)];
  const series=match(oldBar,/<c:ser>.*?<\/c:ser>/su);
  const inside=match(series,/<c:cat>.*?<\/c:val>/su);
  const byValue=inside.replaceAll('c:cat','c:xVal').replaceAll('c:val','c:yVal');
  const secondAxis=b.replace(/<c:title>.*?<\/c:title>/su,'');
  function plot(tag,body){
    const depth=['bar3DChart','surfaceChart','surface3DChart','area3DChart','line3DChart'].includes(tag);
    const radial=/^(pie3D|pie|ofPie|doughnut)Chart$/u.test(tag);
    const both=['scatterChart','bubbleChart'].includes(tag);
    const list=radial?'':(both?element('valAx',val('axId',firstId)+'<c:scaling/>'+val('axPos','b')+val('crossAx',secondId)):a)+secondAxis+(depth?depthAxis:'');
    return replace(source,oldArea,element('plotArea',element(tag,body+(radial?'':axes)+(depth?val('axId',thirdId):''))+list));
  }
  const path=tag=>'chart.plotArea.'+tag+'[0]';
  const add=(ids,name,xml,params={})=>{assert.ok(xml);out.push({ids:ids.map(code),name,xml,valid:true,...params})};
  const bad=(ids,name,xml,where)=>add(ids,name,xml,{valid:false,where});
  const classic=body=>insert(source,'<c:plotArea>',body);
  const after=body=>insert(source,'</c:plotArea>',body);
  const shape=body=>insert(source,'<c:cat>',body);
  const before=body=>insert(source,'<c:chart>',body);
  const manual=body=>replace(source,'<c:layout/>',element('layout',element('manualLayout',body)));
  const view=body=>classic(element('view3D',body));
  const ext=body=>insert(source,'</c:chartSpace>',body);
  const print=body=>ext(element('printSettings',body));
  const picture=body=>shape(element('pictureOptions',body));
  const op=(key,expected,value,more={})=>({key,expected,value,...more});
  const axis=(type,field)=>'chart.plotArea.'+type+'[0].'+field;
  const category=body=>insert(source,'<c:noMultiLvlLbl',body);
  const value=body=>insert(source,'</c:valAx>',body);
  const line=body=>plot('lineChart',val('grouping','standard')+body);
  const point=body=>shape(element('dPt',val('idx',1)+body));
  const trend=body=>shape(element('trendline',body));
  const uncertainty=body=>shape(element('errBars',body));
  const options=(ids,stem,key,tag,xml,valid,invalid,initial,settings={})=>{
    const {percentage,attr,minOnly}=settings;
    const node=(v,suffix=percentage?'%':'')=>attr?xml(v):xml(val(tag,v===undefined?undefined:String(clean(v))+suffix));
    const cycle=(v,next,suffix,mode,scope=ids)=>{
      add(scope,stem+'-'+mode,node(v,suffix),{change:op(key,v??initial,next,{defaulted:v===undefined,percentage:!!percentage}),expect:node(next)});
    };
    const lexemes=Array.isArray(valid)?valid:valid.split(' ');
    const extra=minOnly?[minOnly]:[];
    for(const [j,v]of lexemes.entries()){
      const next=lexemes[(j+1)%lexemes.length];
      cycle(v,next,undefined,'v'+j);
      if(percentage&&family==='transitional')cycle(v,next,'','int'+j,[...ids,...extra]);
    }
    if(initial!==undefined)cycle(undefined,lexemes.find(v=>v!==initial),undefined,'default');
    else bad(ids,stem+'-required',node(undefined),tag);
    for(const [j,v]of (invalid??['unknown']).entries()){
      bad(ids,stem+'-bad'+j,node(v),tag);
      if(percentage&&family==='transitional')bad([...ids,...extra],stem+'-intbad'+j,node(v,''),tag);
    }
    if(percentage&&family==='strict')bad(ids,stem+'-strict-plain',node(lexemes[0],''),tag);
    if(!attr)bad(ids.slice(-1),stem+'-child',node(lexemes[0]).replace(val(tag,clean(lexemes[0])+(percentage?'%':'')),m=>m.replace('/>','><c:v>9</c:v></c:'+tag+'>')),tag);
  };
  const manualKey='chart.title.layout.manualLayout.';
  options([21,22],'layout-target',manualKey+'layoutTarget','layoutTarget',manual,'inner outer',undefined,'outer');
  options([23,24],'layout-mode',manualKey+'xMode','xMode',manual,'edge factor',undefined,'factor');
  for(const [tag,lo] of [['x',-1],['y',-1],['w',0],['h',0]]){
    options([2],'manual-'+tag,manualKey+tag,tag,manual,[lo,.25,1],['invalid']);
    for(const v of [lo-.1,1.1])add([25],'manual-'+tag+'-2016-'+v,manual(val(tag,v)),{oldOnly:true,where:tag});
  }
  const full=val('layoutTarget','inner')+['xMode','yMode','wMode','hMode'].map(k=>val(k,'edge')).join('')+
    val('x',.1)+val('y',.2)+val('w',.8)+val('h',.7)+'<c:extLst/>';
  add([25,26,27],'manual-full',manual(full),{change:op(manualKey+'y',.2,.3),expect:manual(full.replace('0.2','0.3'))});
  add([25,26],'layout-empty',manual(''));add([26],'layout-absent-manual',source);
  add([27],'empty-title',source.replace(/<c:title>.*?<\/c:title>/su,'<c:title/>'));
  bad([25],'coords-order',manual(val('y',.1)+val('x',.1)),'x');
  bad([26],'repeated-layout',replace(source,'<c:layout/>','<c:layout><c:manualLayout/><c:manualLayout/></c:layout>'),'manualLayout');
  bad([27],'title-order',source.replace('<c:title>','<c:title><c:overlay/>'),'tx');
  for(const [id,tag,lo,hi,initial]of [[28,'rotX',-90,90,0],[33,'rotY',0,360,0],[38,'perspective',0,240,30]])
    options([id,id+1],tag,'chart.view3D.'+tag,tag,view,[lo,hi],[lo-1,hi+1,1.25],initial);
  for(const [id,extra,tag,host,make,lo,hi,initial] of [
    [30,211,'hPercent','chart.view3D',view,5,500,100],
    [35,212,'depthPercent','chart.view3D',view,20,2000,100],
    [52,215,'bubbleScale',path('bubbleChart'),s=>plot('bubbleChart',sampleP+s),0,300,100],
    [59,216,'holeSize',path('doughnutChart'),s=>plot('doughnutChart',series+s),1,90,10],
    [65,217,'secondPieSize',path('ofPieChart'),s=>plot('ofPieChart',val('ofPieType','pie')+series+s),5,200,75],
  ])options([id,id+1,id+2],tag,host+'.'+tag,tag,make,[lo,hi],[lo-1,hi+1,lo+.5],initial,{percentage:true,minOnly:extra});
  options([42,43,44],'thickness','chart.floor.thickness','thickness',s=>classic(element('floor',s)),[0,4294967295],[-1,1.5],undefined,{percentage:true});
  const thickness=v=>classic(element('floor',val('thickness',v)));
  for (const v of ['4294967296%','005%'])add([42,43,44],'thickness-lex-'+v.slice(0,-1),thickness(v),{
    change:op('chart.floor.thickness',Number(v.slice(0,-1)),40,{percentage:true}),expect:thickness('40%')});
  bad([42,44],'thickness-int-overflow',thickness('4294967296'),'thickness');
  const bar=path('barChart'),ser=bar+'.ser[0]',lineChart=path('lineChart');
  const Pie=s=>plot('ofPieChart',val('ofPieType','pie')+series+s);
  options([55,56],'bubble-size',path('bubbleChart')+'.sizeRepresents','sizeRepresents',s=>plot('bubbleChart',sampleP+s),'area w',undefined,'area');
  options([57,58],'slice-angle',path('pieChart')+'.firstSliceAng','firstSliceAng',s=>plot('pieChart',series+s),[0,360],[-1,361,3.1],0);
  options([62,63],'split-mode',path('ofPieChart')+'.splitType','splitType',Pie,'auto cust percent pos val',undefined,'auto');
  options([69,70],'label-align',axis('catAx','lblAlgn'),'lblAlgn',s=>replace(source,val('lblAlgn','ctr'),s),'ctr l r');
  options([71,72],'label-place',bar+'.dLbls.dLblPos','dLblPos',s=>replace(source,val('dLblPos','ctr'),s),'bestFit b ctr inBase inEnd l outEnd r t');
  const marker=s=>point(element('marker',s));
  options([78,79],'marker-symbol',ser+'.dPt[0].marker.symbol','symbol',marker,'circle dash diamond dot none picture plus square star triangle x auto');
  options([80,81],'marker-size',ser+'.dPt[0].marker.size','size',marker,[2,72],[1,73,5.2],5);
  const kind=val('trendlineType','linear'),error=val('errBarType','both'),fixed=val('errValType','fixedVal');
  options([84,85],'trend-type',ser+'.trendline[0].trendlineType','trendlineType',trend,'exp linear log movingAvg poly power',undefined,'linear');
  options([86,87],'fit-order',ser+'.trendline[0].order','order',s=>trend(val('trendlineType','poly')+s),[2,6],[1,7,2.5],2);
  options([88,89],'fit-period',ser+'.trendline[0].period','period',s=>trend(val('trendlineType','movingAvg')+s),[2,4294967295],[1,4294967296,2.5],2);
  options([92,93],'error-dir',ser+'.errBars[0].errDir','errDir',s=>uncertainty(s+error+fixed),'x y');
  options([94,95],'error-range',ser+'.errBars[0].errBarType','errBarType',s=>uncertainty(s+fixed),'both minus plus',undefined,'both');
  options([96,97],'error-type',ser+'.errBars[0].errValType','errValType',s=>uncertainty(error+s),'cust fixedVal percentage stdDev stdErr',undefined,'fixedVal');
  options([110,111],'line-group',lineChart+'.grouping','grouping',s=>plot('lineChart',s+series),'percentStacked standard stacked',undefined,'standard');
  options([117,118],'scatter-style',path('scatterChart')+'.scatterStyle','scatterStyle',s=>plot('scatterChart',s+sampleP),'none line lineMarker marker smooth smoothMarker',undefined,'marker');
  options([120,121],'radar-style',path('radarChart')+'.radarStyle','radarStyle',s=>plot('radarChart',s+series),'standard marker filled',undefined,'standard');
  options([123,124],'bar-grouping',bar+'.grouping','grouping',s=>replace(source,val('grouping','clustered'),s),'percentStacked clustered standard stacked',undefined,'clustered');
  options([125,126],'bar-dir',bar+'.barDir','barDir',s=>replace(source,val('barDir','col'),s),'bar col',undefined,'col');
  options([127,128],'bar-shape',path('bar3DChart')+'.shape','shape',s=>plot('bar3DChart',val('barDir','col')+series+s),'cone coneToMax box cylinder pyramid pyramidToMax',undefined,'box');
  options([139,140],'pie-type',path('ofPieChart')+'.ofPieType','ofPieType',s=>plot('ofPieChart',s+series),'pie bar',undefined,'pie');
  options([148,149],'axis-place',axis('catAx','axPos'),'axPos',s=>replace(source,val('axPos','b'),s),'b l r t');
  options([150,151],'cross-origin',axis('catAx','crosses'),'crosses',s=>replace(source,val('crosses','autoZero'),s),'autoZero max min');
  options([152,153],'cross-gap',axis('valAx','crossBetween'),'crossBetween',s=>insert(source,'<c:majorUnit',s),'between midCat');
  options([154,155],'tick-mark',axis('catAx','majorTickMark'),'majorTickMark',s=>replace(source,val('majorTickMark','out'),s),'cross in none out',undefined,'cross');
  options([156,157],'tick-label',axis('catAx','tickLblPos'),'tickLblPos',s=>replace(source,val('tickLblPos','nextTo'),s),'high low nextTo none',undefined,'nextTo');
  options([158,159],'skip',axis('catAx','tickLblSkip'),'tickLblSkip',category,[1,4294967295],[0,4294967296,4.5]);
  const date=body=>replace(source,a,element('dateAx',val('axId',firstId)+'<c:scaling/>'+val('axPos','b')+val('crossAx',secondId)+body));
  options([160,161],'calendar',axis('dateAx','baseTimeUnit'),'baseTimeUnit',date,'days months years',undefined,'days');
  options([162,163],'unit',axis('valAx','majorUnit'),'majorUnit',s=>replace(source,val('majorUnit','10.0'),s),[.00001,1e9],[0,-.1]);
  const units=s=>value(element('dispUnits',s));
  options([164,165],'display-unit',axis('valAx','dispUnits.builtInUnit'),'builtInUnit',units,
    'hundreds thousands tenThousands hundredThousands millions tenMillions hundredMillions billions trillions',undefined,'thousands');
  options([166,167],'picture-mode',ser+'.pictureOptions.pictureFormat','pictureFormat',picture,'stretch stack stackScale');
  options([168,169],'picture-multiplier',ser+'.pictureOptions.pictureStackUnit','pictureStackUnit',picture,[.001,123456789],[0,-1]);
  options([173,174],'axis-polarity',axis('catAx','scaling.orientation'),'orientation',s=>replace(source,val('orientation','minMax'),s),'maxMin minMax',undefined,'minMax');
  options([175,176],'log-base',axis('valAx','scaling.logBase'),'logBase',s=>insert(source,'<c:max',s),[2,1000],[1.999,1000.1]);
  options([197,198],'style','style','style',s=>replace(source,val('style',10),s),[1,48],[0,49,1.5]);
  const setup=v=>print('<c:pageSetup'+(v===undefined?'':' orientation="'+v+'"')+'/>');
  options([203,205],'paper-direction','printSettings.pageSetup@orientation','pageSetup',setup,'default portrait landscape',undefined,'default',{attr:true});
  // Each complex case changes an actual member of the named object. The
  // expected part is built independently of the editor, including siblings.
  const change=(ids,name,key,from,to,make)=>add(ids,name,make(from),{change:op(key,from,to),expect:make(to)});
  const empty=(ids,name,make)=>add(ids,name+'-empty',make(''));
  const stroke=(ids,name,key,make)=>change(ids,name,key+'.spPr.a:ln.a:solidFill.a:srgbClr','244169','862149',v=>make(formatLine(v)));
  const bool=(tag,v)=>val(tag,Number(v));
  const host=(name,fn=classic)=>x=>fn(element(name,x));
  change([15],'language','lang','en-US','zh-CN',v=>insert(source,'<c:style',val('lang',v)));
  bad([15],'language-missing',insert(source,'<c:style','<c:lang/>'),'lang');
  bad([15],'language-children',insert(source,'<c:style','<c:lang val="en"><c:v>en</c:v></c:lang>'),'lang');
  const rotations=val('rotX',32)+val('hPercent','120%')+val('rotY',86)+val('depthPercent','86%');
  change([40],'view-complete','chart.view3D.rAngAx',false,true,v=>view(rotations+bool('rAngAx',v)+val('perspective',36)+'<c:extLst/>'));
  empty([40],'view',view);bad([40],'view-order',view(val('rotY',20)+val('rotX',10)),'rotX');
  for(const tag of ['floor','sideWall','backWall']){
    const surface=host(tag);
    change([41],tag+'-full','chart.'+tag+'.pictureOptions.applyToSides',true,false,
      v=>surface(val('thickness','19%')+formatLine('1276AB')+element('pictureOptions',bool('applyToSides',v))+'<c:extLst/>'));
    empty([41],tag,surface);bad([41],tag+'-order',surface('<c:pictureOptions/>'+val('thickness','20%')),'thickness');
  }
  const table=host('dTable',after);
  change([45],'table-keys','chart.plotArea.dTable.showKeys',true,false,v=>table(bool('showHorzBorder',true)+bool('showVertBorder',false)+bool('showOutline',true)+bool('showKeys',v)+formatLine('FA3287')+'<c:extLst/>'));
  empty([45],'table',table);bad([45],'misplaced-flag',table('<c:showKeys/><c:showOutline/>'),'showOutline');
  const split=body=>Pie(val('splitType','cust')+element('custSplit',body));
  change([64],'split-indices',path('ofPieChart')+'.custSplit.secondPiePt[1]',1,0,v=>split(val('secondPiePt',2)+val('secondPiePt',v)));
  empty([64],'custom',split);bad([64],'wrong-split',split(val('firstSliceAng',3)),'firstSliceAng');
  const fmt=(code,src='')=>'<c:numFmt formatCode="'+code+'"'+src+'/>';
  const label=body=>replace(source,match(source,/<c:dLbls>.*?<\/c:dLbls>/su),element('dLbls',body));
  const single=body=>label(element('dLbl',val('idx',1)+body));
  const d=bar+'.dLbls.dLbl[0].';
  change([68,73,74,75],'point-number',d+'numFmt@formatCode','0.0','0.00%',v=>single('<c:layout/>'+fmt(v,' sourceLinked="0"')+val('dLblPos','r')+'<c:showVal/>'+element('separator',' | ')));
  change([68],'axis-number',axis('valAx','numFmt@sourceLinked'),false,true,v=>replace(source,fmt(0,' sourceLinked="0"'),fmt(0,' sourceLinked="'+Number(v)+'"')));
  add([68],'unlinked-format',single(fmt('General')));
  bad([68],'missing-code',single('<c:numFmt sourceLinked="0"/>'),'numFmt');
  bad([68],'bad-linked',single(fmt('General',' sourceLinked="bad"')),'numFmt');
  add([73,74,75],'point-minimal',single(''));add([75],'point-deleted',single('<c:delete/>'));
  bad([73],'label-order',single('<c:showVal/>'+val('dLblPos','r')),'dLblPos');
  bad([74],'label-layout-order',single(val('dLblPos','ctr')+'<c:layout/>'),'layout');
  bad([75],'label-no-index',label('<c:dLbl><c:delete/></c:dLbl>'),'dLbl');
  bad([75],'label-choice',single('<c:delete/><c:showVal/>'),'showVal');
  change([76,77],'plot-labels',bar+'.dLbls.showLeaderLines',false,true,v=>label(element('dLbl',val('idx',0))+element('dLbl',val('idx',2))+'<c:showVal/>'+bool('showLeaderLines',v)+'<c:leaderLines/><c:extLst/>'));
  empty([76,77],'labels',label);add([77],'plot-deleted',label('<c:delete/>'));
  bad([76],'leaders-order',label('<c:leaderLines/><c:showLeaderLines/>'),'showLeaderLines');
  bad([77],'labels-choice',label('<c:delete/><c:leaderLines/>'),'leaderLines');
  const pointKey=ser+'.dPt[0]';
  change([82,83],'marker-size-in-point',pointKey+'.marker.size',4,9,v=>point('<c:invertIfNegative/>'+element('marker',val('symbol','star')+val('size',v)+formatLine('FF5512')+'<c:extLst/>')+val('explosion',1)+'<c:extLst/>'));
  empty([82],'marker',marker);add([83],'point-index-only',point(''));
  bad([82],'marker-order',marker(val('size',5)+val('symbol','star')),'symbol');
  bad([83],'point-idx',shape('<c:dPt><c:marker/></c:dPt>'),'dPt');
  const trendLabel=x=>trend(kind+element('trendlineLbl',x));
  change([90,91],'trend-label',ser+'.trendline[0].trendlineLbl.numFmt@formatCode','0.0','0.00',v=>trendLabel('<c:layout/>'+fmt(v)+formatLine('239ADF')+'<c:extLst/>'));
  empty([90],'trend-label',trendLabel);
  bad([90],'trend-label-order',trendLabel(fmt('0')+'<c:layout/>'),'layout');
  bad([91],'trendline-missing',trend('<c:dispRSqr/>'),'dispRSqr');
  const sizes=val('errDir','y')+error+fixed;
  change([98],'error-full',ser+'.errBars[0].val',1.5,2.25,v=>uncertainty(sizes+'<c:noEndCap/>'+val('val',v)+formatLine('13476F')+'<c:extLst/>'));
  bad([98],'error-direction',uncertainty(fixed+error),'errValType');
  bad([98],'error-missing-kind',uncertainty(error),'errBars');
  const bars=s=>line(series+element('upDownBars',s));
  const up=s=>bars(val('gapWidth','35%')+element('upBars',s)+'<c:downBars/><c:extLst/>');
  stroke([99,100],'up-bar-paint',lineChart+'.upDownBars.upBars',up);
  empty([99],'up',up);empty([100],'up-down',bars);
  bad([99],'up-order',up('<c:spPr/><c:spPr/>'),'spPr');
  bad([100],'down-order',bars('<c:downBars/><c:upBars/>'),'upBars');
  const drops=s=>line(series+element('dropLines',s));
  stroke([112],'drop-line',lineChart+'.dropLines',drops);
  empty([112],'drops',drops);bad([112],'bad-drop',drops('<c:showVal/>'),'showVal');

  // Scoped series inside each supported host. Keep input series labels,
  // formulas and number caches. Scatter and bubble use xVal and yVal.
  const plotList=[
    [114,'lineChart',102,113,val('grouping','standard')],
    [115,'line3DChart',102,113,val('grouping','standard')],
    [116,'stockChart',102],[119,'scatterChart',103,0,val('scatterStyle','marker')],
    [122,'radarChart',104,0,val('radarStyle','filled')],
    [130,'barChart',105,129,val('barDir','col')],[131,'bar3DChart',105,129,val('barDir','bar')],
    [133,'areaChart',106,132],[134,'area3DChart',106,132],
    [136,'pieChart',107,135],[137,'pie3DChart',107,135],[138,'doughnutChart',107,135],
    [141,'ofPieChart',107,135,val('ofPieType','pie')],[142,'bubbleChart',108],
    [146,'surfaceChart',109,145],[147,'surface3DChart',109,145],
  ];
  for(const [id,tag,seriesId,group,start='']of plotList){
    const hostIds=group?[id,group]:[id];
    const scope=path(tag), paint=scope+'.ser[0]';
    const stock=tag==='stockChart',more=stock?[1,2].map(i=>element('ser',val('idx',i)+val('order',i)+inside)).join(''):'';
    const control=stock?'':val(tag.startsWith('surface')?'wireframe':'varyColors',1);
    const body=[103,108].includes(seriesId)?byValue:inside;
    const run=(main,tail='')=>plot(tag,start+control+main+more+tail);
    const make=content=>run(element('ser',content));
    stroke([101,seriesId,...hostIds,186],tag+'-series',paint,style=>make(primary+element('tx',element('v','Measured'))+style+body));
    add([101,seriesId],tag+'-minimum-series',make(primary));
    bad([101,seriesId],tag+'-idx',make(val('order',0)+body),'order');
    bad([101,seriesId],tag+'-order',make(val('idx',0)+body),body.startsWith('<c:xVal')?'xVal':'cat');
    bad([seriesId],tag+'-invalid-child',make(primary+body+'<c:plotArea/>'),'plotArea');
    if(group){
      bad([group],tag+'-shared-order',plot(tag,start+series+control),tag.startsWith('surface')?'wireframe':'varyColors');
      if([132,135,145].includes(group))add([group],tag+'-shared-empty',plot(tag,start));
    }
    const scoped=series.replace(inside,()=>body);
    const valid=run(scoped);
    if(stock){
      add([id],'stock-four',run(series,element('ser',val('idx',3)+val('order',3)+inside)));
      bad([id],'stock-two',plot(tag,series+sampleP),'stockChart');
      bad([id],'stock-five',run(series,sampleP+sampleP),'ser');
    }else if(/^(?:pie3D|pie|doughnut|ofPie)Chart$/u.test(tag)){
      bad([id],tag+'-axes',run(scoped,val('axId',7)),'axId');
      if(tag!=='ofPieChart')add([id],tag+'-empty',plot(tag,''));
    }else {
      bad([id],tag+'-too-many-axes',run(scoped,val('axId',7)),'axId');
      const last=valid.includes('<c:serAx>')?thirdId:secondId;
      const reduced=replace(valid,val('axId',last),'');
      const extraAxis=['bar3DChart','area3DChart','surfaceChart'].includes(tag);
      if(extraAxis)add([id],tag+'-two-axes',reduced);
      bad([id],tag+'-short-axes',extraAxis?replace(reduced,val('axId',secondId),''):reduced,tag);
    }
    if(start)bad([id],tag+'-missing-tag',replace(valid,start,''),tag);
  }
  const bands=body=>plot('surfaceChart',series+element('bandFmts',body));
  stroke([143,144],'band',path('surfaceChart')+'.bandFmts.bandFmt[1]',s=>bands(element('bandFmt',val('idx',0))+element('bandFmt',val('idx',1)+s)));
  empty([144],'bands',bands);bad([143],'band-index',bands('<c:bandFmt/>'),'bandFmt');
  bad([144],'band-lone-idx',bands(val('idx',2)),'idx');
  bad([186],'no-plots',replace(source,oldArea,'<c:plotArea/>'),'plotArea');
  bad([186],'misplaced-plot',replace(source,oldArea,element('plotArea',a+oldBar+b)),'catAx');
  change([170],'image-tile',ser+'.pictureOptions.pictureStackUnit',1.2,3.4,n=>picture(
    '<c:applyToFront/><c:applyToSides/><c:applyToEnd/>'+val('pictureFormat','stackScale')+val('pictureStackUnit',n)));
  empty([170],'picture',picture);
  bad([170],'picture-order',picture(val('pictureStackUnit',2)+val('pictureFormat','stretch')),'pictureFormat');
  const display=body=>units(val('builtInUnit','thousands')+element('dispUnitsLbl',body));
  change([171,172],'unit-label',axis('valAx','dispUnits.dispUnitsLbl.layout.manualLayout.layoutTarget'),'outer','inner',
    v=>display(element('layout',element('manualLayout',val('layoutTarget',v)))+formatLine('104267')));
  empty([171],'display-label',display);
  change([172],'display-custom',axis('valAx','dispUnits.custUnit'),20,400,n=>units(val('custUnit',n)));
  bad([171],'unit-text-order',display(formatLine('540921')+'<c:layout/>'),'layout');
  bad([172],'units-both',units(val('builtInUnit','thousands')+val('custUnit',2)),'custUnit');
  bad([172],'units-empty',units(''),'dispUnits');
  const scaler=s=>replace(source,'<c:scaling><c:max val="70.0"/><c:min val="0.0"/></c:scaling>',element('scaling',s));
  change([177],'scale-complete',axis('valAx','scaling.max'),40,80,v=>scaler(val('logBase',3)+val('orientation','maxMin')+val('max',v)+val('min',1)+'<c:extLst/>'));
  empty([177],'scale',scaler);bad([177],'reverse-bounds-order',scaler(val('min',.2)+val('max',30)),'max');
  change([181,182],'category-skip',axis('catAx','tickMarkSkip'),2,4,v=>category(val('tickLblSkip',1)+val('tickMarkSkip',v)));
  change([183],'date-minor',axis('dateAx','minorTimeUnit'),'days','months',v=>date('<c:auto/>'+val('lblOffset','78%')+val('baseTimeUnit','days')+val('majorUnit',3)+val('majorTimeUnit','months')+val('minorUnit',1)+val('minorTimeUnit',v)));
  const depth=y=>replace(plot('line3DChart',val('grouping','standard')+series),'</c:serAx>',y+'</c:serAx>');
  change([184],'series-skip',axis('serAx','tickLblSkip'),2,3,v=>depth(val('tickLblSkip',v)+val('tickMarkSkip',3)));
  change([185],'value-major',axis('valAx','minorUnit'),2,4,v=>replace(source,val('minorUnit',5),val('minorUnit',v)));
  for(const field of ['axId','crossAx','axPos','scaling']){
    const broken=field==='scaling'?a.replace(/<c:scaling>.*?<\/c:scaling>/su,''):a.replace(new RegExp('<c:'+field+' [^>]+/>','u'),'');
    bad([181],'axis-required-'+field,replace(source,a,broken),field);
  }
  bad([181],'axis-cross-choice',replace(source,val('crosses','autoZero'),val('crosses','autoZero')+val('crossesAt',1)),'crossesAt');
  add([181],'axis-numeric-cross',replace(source,val('crosses','autoZero'),val('crossesAt',1)));
  bad([182],'category-order',category(val('tickMarkSkip',1)+val('tickLblSkip',1)),'tickLblSkip');
  bad([183],'date-order',date(val('minorTimeUnit','months')+val('majorUnit',2)),'majorUnit');
  bad([184],'series-order',depth(val('tickMarkSkip',1)+val('tickLblSkip',1)),'tickLblSkip');
  bad([185],'value-order',value(val('crossBetween','between')),'crossBetween');
  const pivot=host('pivotFmts');
  change([187,188],'pivot-marker','chart.pivotFmts.pivotFmt[1].marker.symbol','auto','triangle',v=>pivot(
    element('pivotFmt',val('idx',0))+element('pivotFmt',val('idx',6)+formatLine('194E67')+element('marker',val('symbol',v))+'<c:extLst/>')));
  empty([188],'pivot',pivot);
  bad([187],'pivot-fmt-index',pivot('<c:pivotFmt><c:marker/></c:pivotFmt>'),'marker');
  bad([188],'pivot-entry',pivot(val('idx',0)),'idx');
  const entry=body=>replace(source,val('legendPos','b'),val('legendPos','b')+body);
  const legend=body=>entry(element('legendEntry',val('idx',0)+body)+element('legendEntry',val('idx',1)+'<c:delete/>'));
  const labelText=v=>'<c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr b="'+Number(v)+'"/></a:pPr></a:p></c:txPr>';
  change([191,192,193],'legend-text','chart.legend.legendEntry[0].txPr.a:p[0].a:pPr.a:defRPr@b',false,true,v=>legend(labelText(v)));
  empty([191,192],'legend-entry',legend);
  add([193],'no-legend-properties',source.replace(/<c:legend>.*?<\/c:legend>/su,'<c:legend/>'));
  bad([191],'duplicate-text',legend(labelText(true)+labelText(false)),'txPr');
  bad([192],'legend-choice',legend('<c:delete/>'+labelText(false)),'txPr');
  bad([192],'legend-no-idx',entry('<c:legendEntry/>'),'legendEntry');
  bad([193],'legend-position-late',entry('<c:legendPos val="r"/>'),'legendPos');
  change([196],'auto-title','chart.autoTitleDeleted',false,true,v=>replace(source,val('autoTitleDeleted',0),bool('autoTitleDeleted',v)));
  bad([196],'chart-no-plot',replace(source,oldArea,''),'legend');
  bad([196],'chart-two-plots',replace(source,oldArea,oldArea+oldArea),'plotArea');
  const pivotSource=host('pivotSource',before);
  change([199],'pivot-id','pivotSource.fmtId',1,2,v=>pivotSource(element('name','Review!Gauges')+val('fmtId',v)+'<c:extLst/><c:extLst/>'));
  bad([199],'pivot-source-name',pivotSource(val('fmtId',6)),'fmtId');
  bad([199],'pivot-source-format',pivotSource(element('name','Review!Gauges')),'pivotSource');
  const protection=host('protection',before);
  change([200],'protect-selection','protection.selection',false,true,v=>protection(bool('chartObject',false)+bool('data',false)+bool('formatting',false)+bool('selection',v)+bool('userInterface',false)));
  empty([200],'protection',protection);bad([200],'protection-order',protection('<c:selection/><c:data/>'),'data');
  const heads=element('oddHeader','Channel')+element('oddFooter','South')+element('evenHeader','Section')+
    element('evenFooter','North')+element('firstHeader','Lab')+element('firstFooter','Start');
  for(const [name,initial] of [['alignWithMargins',true],['differentOddEven',false],['differentFirst',false]]){
    const hf=s=>print('<c:headerFooter'+s+'>'+heads+'</c:headerFooter>');
    add([201],'header-'+name,hf(''),{change:op('printSettings.headerFooter@'+name,initial,!initial,{defaulted:true}),
      expect:hf(' '+name+'="'+Number(!initial)+'"')});
  }
  add([201],'header-empty',print('<c:headerFooter/>'));
  bad([201],'order-header',print('<c:headerFooter><c:evenFooter/><c:oddHeader/></c:headerFooter>'),'oddHeader');
  const margins=(exclude='')=>'<c:pageMargins'+['l','r','t','b','header','footer'].filter(name=>name!==exclude).map((key,i)=>' '+key+'="0.'+(i+2)+'"').join('')+'/>';
  for(const k of ['l','r','t','b','header','footer'])bad([202],'margin-without-'+k,print(margins(k)),'pageMargins');
  change([202,206],'margin-left','printSettings.pageMargins@l',.2,.75,v=>print('<c:headerFooter/>'+margins().replace('0.2',v)+'<c:pageSetup/>'));
  for(const [name,initial,value]of [['paperSize',1,9],['firstPageNumber',1,3],['blackAndWhite',false,true],['draft',false,true],['useFirstPageNumber',false,true],['horizontalDpi',600,300],['verticalDpi',600,1200],['copies',1,4]]){
    add([205],'paper-'+name,print('<c:pageSetup/>'),{change:op('printSettings.pageSetup@'+name,initial,value,{defaulted:true}),
      expect:print('<c:pageSetup '+name+'="'+clean(value)+'"/>')});
  }
  for(const n of [0,48,49,119])add([205],'paper-old-'+n,print('<c:pageSetup paperSize="'+n+'"/>'),{oldOnly:true,where:'pageSetup'});
  for(const n of [2,47,50,118])change([205],'paper-valid-'+n,'printSettings.pageSetup@paperSize',n,1,
    v=>print('<c:pageSetup paperSize="'+v+'" paperHeight="29.7cm" paperWidth="21cm"/>'));
  bad([205],'paper-measure',print('<c:pageSetup paperWidth="-8in"/>'),'pageSetup');
  empty([206],'print',print);
  bad([206],'print-order',print('<c:pageSetup/><c:pageMargins/>'),'pageMargins');
  const legacy=print('<c:pageSetup/><c:legacyDrawingHF r:id="legacy"/>');
  if(family==='strict')bad([206],'legacy-print',legacy,'legacyDrawingHF');
  else add([206],'legacy-print',legacy);
  const origin=val('autoUpdate',0);
  change([204],'workbook-refresh','externalData.autoUpdate',false,true,v=>replace(source,origin,bool('autoUpdate',v)));
  add([204],'workbook-default',replace(source,origin,''));
  bad([204],'workbook-id',replace(source,' r:id="rId1"',''),'externalData');
  bad([204],'workbook-duplicate',replace(source,origin,origin+origin),'autoUpdate');
  change([207,208],'chart-root','roundedCorners',false,true,v=>insert(source,'<c:style',bool('roundedCorners',v)));
  bad([207],'root-no-chart',source.replace(/<c:chart>.*?<\/c:chart>/su,''),'chart');
  bad([207],'space-order',classic('<c:style val="2"/>'),'style');
  bad([208],'wrong-chart-root',after('<c:chartSpace/>'),'chartSpace');
  bad([208],'foreign-chart-space',after('<p:chartSpace xmlns:p="urn:review"/>'),'chartSpace');
  const cat=match(series,/<c:cat>.*?<\/c:cat>/su);
  const pointText=(i,v)=>'<c:pt idx="'+i+'">'+element('v',v)+'</c:pt>';
  const level=(leaf,outer,formula,empty=false)=>{
    const parents=element('lvl',pointText(0,'Intake')+pointText(1,outer)+pointText(2,'Return'));
    const items=element('lvl',pointText(0,'South')+pointText(1,leaf)+pointText(2,'East'));
    const cache=val('ptCount',3)+items+parents+'<c:extLst/>';
    return element('cat',element('multiLvlStrRef',element('f',formula)+element('multiLvlStrCache',empty?'':cache)));
  };
  const refs=["'Review Data'!$F$2:$G$4","'Review Data'!$F$7:$H$8"];
  for(const [mode,formula]of refs.entries())for(const levelIndex of [0,1]){
    const make=(leaf,outer)=>source.replaceAll(cat,()=>level(leaf,outer,formula));
    const expected=levelIndex?'Outflow':'West',next=levelIndex?'Outlet':'Center';
    add([16,17,18,19],'hierarchy-'+mode+'-'+levelIndex,make('West','Outflow'),{
      category:{levelIndex,pointIndex:1,expected,value:next},mode,
      expect:make(levelIndex?'West':next,levelIndex?next:'Outflow'),
    });
  }
  const sampled=replace(source,cat,level('West','Outflow',refs[0]));
  const numbers=match(series,/<c:numRef>.*?<\/c:numRef>/su);
  const numeric=match(numbers,/<c:numCache>.*?<\/c:numCache>/su).replaceAll('c:numCache','c:numLit');
  const labels=match(cat,/<c:strCache>.*?<\/c:strCache>/su).replaceAll('c:strCache','c:strLit');
  for (const [kind,content,sample] of [['numRef',element('cat',numbers),'39'],['numLit',element('cat',numeric),'39'],
      ['strRef',cat,'Batch 32'],['strLit',element('cat',labels),'Batch 32']]){
    add([19],'category-'+kind,replace(source,cat,content),{axisLabel:sample});
    bad([19],'category-extra-'+kind,replace(source,cat,content.replace('</c:cat>','<c:numLit/></c:cat>')),'numLit');
  }
  const xy=tag=>plot('scatterChart',val('scatterStyle','marker')+element('ser',primary+
    element('xVal',tag)+element('yVal',numeric)));
  for (const [kind,data] of [['numRef',numbers],['numLit',numeric]]) {
    add([19],'x-source-'+kind,xy(data),{axisX:39});
    bad([19],'x-conflict-'+kind,xy(data+labels),'strLit');
  }
  const originalLevel=match(sampled,/<c:lvl>.*?<\/c:lvl>/su);
  const originalCache=match(sampled,/<c:multiLvlStrCache>.*?<\/c:multiLvlStrCache>/su);
  const formula=element('f',refs[0]);
  add([16],'empty-level',replace(sampled,originalLevel,'<c:lvl/>'));
  add([17],'empty-cache',replace(sampled,originalCache,'<c:multiLvlStrCache/>'));
  add([18],'ref-only',replace(sampled,originalCache,''));
  bad([16],'level-child',replace(sampled,originalLevel,'<c:lvl><c:v>1</c:v></c:lvl>'),'lvl');
  bad([17],'cache-order',replace(sampled,originalLevel,originalLevel+val('ptCount',1)),'ptCount');
  bad([18],'ref-no-formula',replace(sampled,formula,''),'multiLvlStrRef');
  bad([18],'ref-wrong-order',replace(sampled,formula+originalCache,originalCache+formula),'multiLvlStrRef');
  bad([19],'category-none',replace(source,cat,'<c:cat/>'),'cat');
  bad([19],'category-choice',replace(sampled,'</c:cat>','<c:strLit/></c:cat>'),'strLit');
  const rich=match(source,/<c:rich>.*?<\/c:rich>/su);
  const str=match(series,/<c:strRef>.*?<\/c:strRef>/su);
  const plain=element('rich','<a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Updated gauge</a:t></a:r></a:p>');
  add([14],'title-rich',source,{newTitle:'Updated gauge',oldTitle:'Valve pressure by batch',expect:source.replace('Valve pressure by batch','Updated gauge')});
  add([14],'title-ref',replace(source,rich,str),{newTitle:'Updated gauge',oldTitle:'Measured',expect:replace(source,rich,plain)});
  bad([14],'title-choice',replace(source,rich,str+rich),'rich');
  bad([14],'title-missing',replace(source,rich,''),'tx');
  return out;
}
