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
import { packageFile } from '../../document-check.mjs';
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {unzipSync,strFromU8} from 'fflate';

// Use the installed schema to enumerate the input domain independently of
// the editor's token and parameter lookup tables.
function enumeration(family) {
  const file='OfficeOpenXML-XMLSchema-'+(family==='strict'?'Strict':'Transitional')+'.zip';
  const bundle=unzipSync(readFileSync(packageFile('document/assets/ooxml-schemas/')+file));
  const schema=strFromU8(Object.entries(bundle).find(([k])=>k.endsWith('dml-diagram.xsd'))[1]);
  return name=>{
    const start=schema.indexOf('<xsd:simpleType name="ST_'+name+'"');
    assert.ok(start>=0,name);
    const list=[...schema.slice(start,schema.indexOf('</xsd:simpleType>',start)).matchAll(/<xsd:enumeration value="([^"]+)"/gu)].map(m=>m[1]);
    assert.ok(list.length>=2,name);return list;
  };
}
const roots={layout:'layoutDef',data:'dataModel',colors:'colorsDef',quickStyle:'styleDef'};
const id=n=>'DS-'+String(n).padStart(3,'0');
const tag=(name,attributes='',children='')=>'<dgm:'+name+attributes+(children?'>'+children+'</dgm:'+name+'>':'/>');
const at=(name,value)=>value===undefined?'':' '+name+'="'+value+'"';
const patch=(key,expected,value,more={})=>({key,expected,value,...more});
const raw=(key,expected,more={})=>({key,expected,...more});
const list=key=>key+'.layoutNode[0]';
const layout=list('layout');
const data='data.ptLst[0].pt[0]';
const node=body=>tag('layoutNode','',body);
const field=(name,attribute='val')=>layout+'.'+name+'[0]@'+attribute;

export function diagramCases(family,parts,document) {
  const cases=[],values=enumeration(family);
  const ns=parts.layout.match(/xmlns:dgm="([^"]+)"/u)[1];
  const drawing=ns.replace(/\/diagram$/u,'/main');
  const envelope=(part,body)=>tag(roots[part],' xmlns:dgm="'+ns+'" xmlns:a="'+drawing+'"',body);
  const add=(ids,name,part,xml,props={})=>{
    cases.push({ids:ids.map(id),name,part,xml,...props});
  };
  const good=(ids,name,part,body,expected,changes,props={})=>add(ids,name,part,envelope(part,body),{
    changes,expected:envelope(part,expected),...props,
  });
  const bad=(ids,name,part,body,error,props={})=>add(ids,name,part,envelope(part,body),{error,...props});
  const keep=(ids,name,part,body,props={})=>add(ids,name,part,envelope(part,body),props);
  function cycle(ids,stem,part,choices,build,key,error,settings={}) {
    const {initial,invalid=['unknown'],issue,extra,guard,prepare}=settings;
    const trials=typeof choices==='string'?values(choices):choices;
    function direct(suffix,before,after){
      const value=before??initial;
      const changes=[patch(key,value,after,{defaulted:before===undefined,...prepare?.(value,after)})];
      if(extra)changes.push(...extra(value,after));
      good(ids,stem+'-'+suffix,part,build(before),build(after),changes,guard&&suffix===0?{guard}:{});
    }
    trials.forEach((val,i)=>direct(i,val,trials[(i+1)%trials.length]));
    if(initial!==undefined)direct('default',undefined,trials.find(v=>v!==initial));
    invalid.forEach((value,i)=>{
      const name=stem+'-bad'+(i||'');
      if(issue)add(ids,name,part,envelope(part,build(value)),{
        issue,readings:[raw(key,value,{issue})],reject:[patch(key,value,'unsupported-v2')],raw:value});
      else bad(ids,name,part,build(value),error,{raw:value});
    });
  }
  const vars=body=>node(tag('varLst','',body));
  for(const [ids,stem,tagName,choices,initial]of [
    [[60,69,75],'direction','dir','Direction','norm'],
    [[61,70],'branch','hierBranch','HierBranchStyle','std'],
    [[62,71],'animate','animOne','AnimOneStr','one'],
    [[63,72],'levels','animLvl','AnimLvlStr','none'],
    [[73,74],'resize','resizeHandles','ResizeHandlesStr','rel'],
    [[64],'org','orgChart',['true','false','1','0'],'false'],
    [[68],'bullet','bulletEnabled',['true','false','0','1'],'false'],
    [[65,66],'max','chMax',['-1','0','2147483647'],'-1'],
    [[65,67],'pref','chPref',['-1','1','2147483647'],'-1'],
  ]){
    const make=v=>vars(tag(tagName,at('val',v)));
    cycle(ids,stem,'layout',choices,make,layout+'.varLst[0].'+tagName+'[0]@val',tagName,
      {initial,invalid:tagName.startsWith('ch')?['-2','2147483648','1.5']:['unknown'],guard:'other'});
  }
  keep([75],'variables-empty','layout',vars(''));
  bad([75],'variables-order','layout',vars(tag('animLvl')+tag('dir')),'dir');
  const algorithm=(value,fields='',body='')=>node(tag('alg',at('type',value)+fields,body));
  cycle([37,88],'alg','layout','AlgorithmType',v=>algorithm(v),field('alg','type'),'alg',{guard:'flow'});
  bad([37],'alg-required','layout',algorithm(undefined),'alg');
  const param=(name,val)=>algorithm('lin','',tag('param',at('type',name)+at('val',val)));
  const prefix=layout+'.alg[0].param[0]@';
  for(const [number,key,kind]of [
    [103,'horzAlign','DiagramHorizontalAlignment'],[104,'vertAlign','VerticalAlignment'],
    [105,'chDir','ChildDirection'],[106,'chAlign','ChildAlignment'],[107,'secChAlign','SecondaryChildAlignment'],
    [108,'linDir','LinearDirection'],[109,'secLinDir','SecondaryLinearDirection'],[110,'stElem','StartingElement'],
    [111,'rotPath','RotationPath'],[112,'ctrShpMap','CenterShapeMapping'],[113,'bendPt','BendPoint'],
    [114,'connRout','ConnectorRouting'],[115,'begSty','ArrowheadStyle'],[116,'dim','ConnectorDimension'],
    [117,'begPts','ConnectorPoint'],[118,'nodeHorzAlign','NodeHorizontalAlignment'],
    [119,'nodeVertAlign','NodeVerticalAlignment'],[120,'fallback','FallbackDimension'],[121,'txDir','TextDirection'],
    [122,'pyraAcctPos','PyramidAccentPosition'],[123,'pyraAcctTxMar','PyramidAccentTextMargin'],
    [124,'txBlDir','TextBlockDirection'],[125,'txAnchorHorz','TextAnchorHorizontal'],
    [126,'txAnchorVert','TextAnchorVertical'],[127,'parTxLTRAlign','DiagramTextAlignment'],
    [128,'autoTxRot','AutoTextRotation'],[129,'grDir','GrowDirection'],[130,'flowDir','FlowDirection'],
    [131,'contDir','ContinueDirection'],[132,'bkpt','Breakpoint'],[133,'off','Offset'],[134,'hierAlign','HierarchyAlignment'],
  ]) {
    cycle([36,56,number],key+'-param','layout',kind,v=>param(key,v),prefix+'val','param',
      {issue:'unsupported-parameter',guard:'notSupported'});
  }
  // All ids are checked, including their resulting typed values. Do not
  // infer an enum from the XSD union alone: it also accepts free text.
  const samples='ctr mid vert l none fromL none node beg curve auto arr 2D alongPath fNode l t 1D fromT bef step horz ctr mid none b l ctr r l none tL row revDir endCnv off tL 2 1 90 180 1.5 1.15 0.5 1.2 3.5 true false Node Background Name Start End tCtr bCtr'.split(' ');
  const keys=values('ParameterId');
  assert.equal(keys.length,samples.length);
  keys.forEach((key,i)=>{
    const j=(i+1)%keys.length;
    const changes=[patch(prefix+'type',key,keys[j])];
    if(samples[i]!==samples[j])changes.push(patch(prefix+'val',samples[i],samples[j]));
    good([36,56,97],'pair-'+key,'layout',param(key,samples[i]),param(keys[j],samples[j]),changes);
  });
  bad([36,97],'parameter-missing-id','layout',param(undefined,'a'),'param');
  bad([36,56],'parameter-missing-value','layout',param('horzAlign',undefined),'param');
  bad([36,97],'parameter-invalid-id','layout',param('unknownKey','l'),'param');
  const direct=(ids,name,part,make,key,from,to,props={})=>good(ids,name,part,make(from),make(to),[patch(key,from,to)],props);
  for(const [part,names,header] of [['colors',[1,2,3,4,9,10],11],['layout',[46,47,44,45,48,49],50],
      ['quickStyle',[76,77,78,79,82,83],84]]){
    const [heading,summary,catId,catsId,definition,entry]=names;
    const tail=part==='layout'?node(''):part==='quickStyle'?tag('styleLbl',at('name','Valve')):'';
    const label=tag('title',at('val','Gate')),description=tag('desc',at('val','South'));
    for(const [tagName,tagId]of [['title',heading],['desc',summary]]){
      const make=v=>tag(tagName,at('lang','zh-CN')+at('val','闸位'))+tag(tagName,at('val',v))+tail;
      const target=part+'.'+tagName+'[1]';
      direct([tagId,definition,entry],part+'-'+tagName,part,make,target+'@val','South','North and East',
        {readings:[raw(target+'@lang','',{defaulted:true})]});
      bad([tagId],part+'-missing-'+tagName,part,make(undefined),tagName);
      bad([tagId],part+'-nested-'+tagName,part,tag(tagName,' val="Gate"',tag('cat'))+tail,tagName);
    }
    const cats=(uri,pri)=>tag('catLst','',tag('cat',at('type',uri)+at('pri',pri)))+tail;
    cycle([catId,catsId],part+'-priority',part,['0','4294967295'],v=>cats('urn:canal:valve',v),part+'.catLst[0].cat[0]@pri','cat',
      {invalid:['-1','4294967296','1.2']});
    bad([catId],part+'-no-uri',part,cats(undefined,1),'cat');
    bad([catId],part+'-no-pri',part,cats('urn:canal',undefined),'cat');
    bad([catsId],part+'-wrong-cats',part,tag('catLst','',label)+tail,'title');
    keep([catsId],part+'-empty-cats',part,tag('catLst')+tail);
    keep([definition],part+'-minimal',part,tail,{readings:[
      raw(part+'@uniqueId','',{defaulted:true}),
      ...(part==='layout'?[raw('layout@defStyle','',{defaulted:true})]:[]),
    ]});
    bad([definition],part+'-late-title',part,description+label+tail,'title');
    bad([entry],part+'-recursive-root',part,tag(roots[part])+tail,roots[part]);
    if(part!=='colors')bad([definition],part+'-no-content',part,label+description,roots[part]);
    // The six old global header roots belong to 2016. Bind them directly
    // under a legal extension slot, keeping the ordinary title separate.
    const extension=child=>label+tail+tag('extLst','','<a:ext uri="urn:canal:gallery">'+child+'</a:ext>'+
      '<a:ext uri="urn:canal:other"><x:tag xmlns:x="urn:canal:other" id="hold"/></a:ext>');
    const kind=roots[part]+'Hdr';
    const start=part+'.headers[0].'+kind;
    const makeHeader=(body,attrs=' uniqueId="urn:canal:series"')=>tag(kind,attrs,body);
    const fullHeader=makeHeader(label+description);
    const headerList=items=>tag(kind+'Lst','',items);
    const headerEdit=v=>makeHeader(tag('title',at('val',v))+description);
    for (const list of [false,true]){
      const prefix=list?start+'Lst.'+kind+'[1]':start;
      const parent=child=>extension(list?headerList(fullHeader+child):child);
      const ids=list?[header+2,header+3]:[header,header+1];
      const mode=part+(list?'-gallery':'-header');
      const readings=[raw(prefix+'@resId','0',{defaulted:true})];
      if(part==='layout')readings.push(raw(prefix+'@defStyle','',{defaulted:true}));
      direct(ids,mode,part,v=>parent(headerEdit(v)),prefix+'.title[0]@val','Gate','Weir',{legacy:true,readings});
      bad(ids,mode+'-misplaced',part,list?extension(headerList(label)):parent(makeHeader(fullHeader)),kind,{legacy:true});
      if(list)keep(ids,mode+'-empty',part,extension(headerList('')),{legacy:true});
      else{
        bad(ids,mode+'-no-id',part,parent(makeHeader(label+description,'')),kind,{legacy:true});
        bad(ids,mode+'-no-title',part,parent(makeHeader(description)),kind,{legacy:true});
        bad(ids,mode+'-no-desc',part,parent(makeHeader(label)),kind,{legacy:true});
        bad(ids,mode+'-resid',part,parent(makeHeader(label+description,' uniqueId="gate" resId="2147483648"')),kind,{legacy:true});
      }
    }
  }
  const styleColor=body=>tag('styleLbl',at('name','Ramp'),body);
  const colorKey='colors.styleLbl[0].';
  for (const [attribute,initial,choices,scope,stem] of [['meth','span','ClrAppMethod',[5,7,8],'colors'],['hueDir','cw','HueDir',[6,7,8],'hue']]){
    const paint='<a:srgbClr val="056495"/><a:schemeClr val="accent1"/>';
    const fill=v=>styleColor(tag('fillClrLst',at(attribute,v),paint));
    cycle(scope,stem,'colors',choices,fill,colorKey+'fillClrLst[0]@'+attribute,'fillClrLst',{initial});
  }
  for(const name of ['fillClrLst','linClrLst','effectClrLst','txLinClrLst','txFillClrLst','txEffectClrLst']){
    const fill=v=>styleColor(tag(name,at('meth',v)));
    direct([7,8],'color-'+name,'colors',fill,colorKey+name+'[0]@meth','span','repeat');
    bad([7],name+'-bad-member','colors',styleColor(tag(name,'',tag('title'))),name);
  }
  keep([8],'color-label-empty','colors',styleColor(''));
  bad([8],'color-label-name','colors',tag('styleLbl'),'styleLbl');
  bad([8],'color-label-order','colors',styleColor(tag('linClrLst')+tag('fillClrLst')),'fillClrLst');
  const labelStyle=body=>tag('styleLbl',at('name','Valve'),body);
  const styleText=body=>labelStyle(tag('txPr','',body));
  cycle([80,81],'label-style','quickStyle',['0','12700'],v=>styleText('<a:flatTx'+at('z',v)+'/>'),
    'quickStyle.styleLbl[0].txPr[0].a:flatTx[0]@z','flatTx',{initial:'0',invalid:['invalid']});
  keep([80],'label-no-3d','quickStyle',styleText(''));
  keep([81],'label-no-children','quickStyle',labelStyle(''));
  bad([80],'label-3d-choice','quickStyle',styleText('<a:flatTx/><a:sp3d/>'),'sp3d');
  bad([81],'style-label-name','quickStyle',tag('styleLbl'),'styleLbl');
  bad([81],'style-label-twice','quickStyle',labelStyle(tag('txPr')+tag('txPr')),'txPr');
  const points=body=>tag('ptLst','',body);
  const point=(n,kind,body='')=>tag('pt',at('modelId',n)+at('type',kind),body);
  cycle([15,16,17,21,22],'point-type','data','PtType',v=>points(point(1,v)),data+'@type','pt',{initial:'node'});
  const edge=v=>points(point(1,'doc')+point(2,'node'))+tag('cxnLst','',
    tag('cxn',' modelId="3" srcId="1" destId="2" srcOrd="0" destOrd="0"'+at('type',v)));
  const edgeKey='data.cxnLst[0].cxn[0]';
  cycle([18,19,20],'edge-type','data','CxnType',edge,edgeKey+'@type','cxn',{initial:'parOf'});
  const edgeSample=edge(undefined);
  const readings=[raw(data+'@cxnId','0',{defaulted:true}),raw(edgeKey+'@parTransId','0',{defaulted:true}),
    raw(edgeKey+'@sibTransId','0',{defaulted:true}),raw(edgeKey+'@presId','',{defaulted:true})];
  direct([16,19],'ordering','data',v=>edgeSample.replace('srcOrd="0"','srcOrd="'+v+'"'),edgeKey+'@srcOrd','0','1',{readings});
  for(const field of ['modelId','srcId','destId','srcOrd','destOrd'])bad([19],'edge-missing-'+field,'data',
    edgeSample.replace(new RegExp(' '+field+'="'+(field==='modelId'?'3':'\\d')+'"','u'),''),'cxn');
  keep([17,21],'empty-data','data',points(''));
  keep([20],'empty-edges','data',points('')+tag('cxnLst'));
  bad([16],'missing-point-id','data',points(tag('pt')),'pt');
  bad([16],'props-after-text','data',points(point(1,'node',tag('spPr')+tag('prSet'))),'prSet');
  bad([17],'point-order','data',points(tag('cxn')),'cxn');
  bad([20],'edge-order','data',points('')+tag('cxnLst','',tag('pt')),'pt');
  bad([21],'without-points','data',tag('cxnLst'),'cxnLst');
  bad([22],'nested-data','data',points('')+tag('dataModel'),'dataModel');
  const prop=(n,v)=>points(point(1,'node',tag('prSet',at(n,v))));
  for(const tagName of ['custScaleX','custScaleY','custLinFactX','custLinFactY','custLinFactNeighborX','custLinFactNeighborY','custRadScaleRad','custRadScaleInc']){
    cycle([58,59],tagName,'data',['-0.25%','0%','250.5%'],v=>prop(tagName,v),data+'.prSet[0]@'+tagName,'prSet',
      {invalid:['1.5','4%%',family==='strict'?'25000':'2147483648'],prepare:()=>({unit:'percent'})});
  }
  if(family==='transitional')cycle([58,59],'scale-int','data',['-2147483648','0','2147483647'],v=>prop('custScaleX',v),
    data+'.prSet[0]@custScaleX','prSet',{invalid:['-2147483649','2147483648'],prepare:()=>({unit:'thousandth-percent'})});
  keep([59],'empty-properties','data',points(point(1,'node',tag('prSet'))));
  bad([59],'properties-order','data',points(point(1,'node',tag('prSet','',tag('style')+tag('presLayoutVars')))),'presLayoutVars');
  const guid='{CF27AB2C-BB14-4B40-904D-B6EA87CD6BE6}';
  const association=id=>tag('sampData','',tag('dataModel','',points(
    point(-2147483648,'node')+point(2147483647,'node')+point(guid,'asst')+
    point(4,'pres',tag('prSet',at('presAssocID',id))))))+node('');
  const owner='layout.sampData[0].dataModel[0].ptLst[0].pt[3].prSet[0]@presAssocID';
  cycle([57],'model-link','layout',['-2147483648',guid,'2147483647'],association,owner,'prSet',
    {invalid:['-2147483649','2147483648','invalid','{cf27ab2c-bb14-4b40-904d-b6ea87cd6be6}'],guard:'99'});

  const each=name=>layout+'.forEach[0]@'+name;
  const iterator=(name,v)=>node(tag('forEach',at(name,v)));
  for(const [scope,name,stem,range,initial,invalid]of [
    [[89,90],'axis','type-axis','AxisType','none',['self foreign','not-an-axis']],
    [[95,96],'ptType','type-nodes','ElementType','all',['all object','invalid']],
    [[98],'st','start',['-2147483648','0','2147483647','-1 2 +4'],'1',['-2147483649','2147483648','1 2.1']],
    [[98],'step','step',['-2147483648','0','2147483647','-3 4 8'],'1',['-2147483649','2147483648','2 3.5']],
    [[99],'cnt','count',['0','4294967295','1 2 3'],'0',['-1','4294967296','0 1.2']],
    [[100],'hideLastTrans','hide',['true','false','1','0','false true 0 1'],'true',['0 foo','2']],
  ]) cycle([23,39,...scope],stem,'layout',range,v=>iterator(name,v),each(name),'forEach',{initial,invalid});
  for(const [number,name,before,after]of [[90,'axis','self  des','ch root'],[96,'ptType','node asst','all doc']]){
    direct([number,23,39],name+'-spaced','layout',v=>iterator(name,v),each(name),before,after);
  }
  keep([23,39],'no-iteration','layout',iterator('st',undefined),{readings:[raw(each('name'),'',{defaulted:true}),raw(each('ref'),'',{defaulted:true})]});
  bad([39],'bad-iteration-child','layout',node(tag('forEach','',tag('varLst'))),'varLst');
  bad([23,90],'axis-list-invalid','layout',iterator('axis','ch none wrong'),'forEach');
  const pres=v=>node(tag('presOf',at('axis',v),tag('extLst')));
  direct([23,30],'present-axis','layout',pres,field('presOf','axis'),'self','des');
  keep([30],'present-empty','layout',node(tag('presOf')));
  bad([30],'present-order','layout',node(tag('presOf','',tag('varLst'))),'varLst');
  const constraint=(name,v)=>node(tag('constrLst','',tag('constr',(name==='type'?'':' type="w"')+at(name,v))));
  const constraintKey=layout+'.constrLst[0].constr[0]@';
  for (const [scope,stem,name,choices,initial] of [
    [[24,93],'constraint-type','type','ConstraintType'],
    [[24,94],'scope','for','ConstraintRelationship','self'],
    [[24,95],'scope-type','ptType','ElementType','all'],
    [[25,94],'ref-for','refFor','ConstraintRelationship','self'],
    [[25,95],'ref-type','refPtType','ElementType','all'],
    [[25,93],'ref-bounds','refType',['none','w','rMarg'],'none'],
    [[91],'operator','op','BoolOperator','none'],
    [[], 'constraint-value','val',['0','1.5','-3.25e2'],'0'],
    [[], 'constraint-factor','fact',['0','1','2.75'],'1'],
  ]) cycle([...scope,26,27],stem,'layout',choices,v=>constraint(name,v),constraintKey+name,'constr',{initial});
  const combo=v=>node(tag('constrLst','',tag('constr',' type="h"')+tag('constr',' type="w" refType="h"'+at('forName',v))));
  const c=layout+'.constrLst[0].constr[1]@';
  direct([24,25,26,27],'named-constraint','layout',combo,c+'forName','Port','Track',
    {readings:[raw(c+'refForName','',{defaulted:true}),raw(constraintKey+'forName','',{defaulted:true})]});
  keep([27],'constraints-empty','layout',node(tag('constrLst')));
  bad([24,26],'constraint-missing-type','layout',constraint('type',undefined),'constr');
  bad([27],'constraint-misplaced','layout',node(tag('constrLst','',tag('rule',' type="w"'))),'rule');
  const rule=(name,value)=>node(tag('ruleLst','',tag('rule',' type="w"'+at(name,value))));
  for(const attr of ['val','fact','max'])cycle([28,29],'rule-'+attr,'layout',['2','-2.5','NaN'],v=>rule(attr,v),
    layout+'.ruleLst[0].rule[0]@'+attr,'rule',{initial:'NaN'});
  keep([29],'rule-empty','layout',node(tag('ruleLst')));
  bad([28],'rule-required','layout',node(tag('ruleLst','',tag('rule'))),'rule');
  bad([29],'rule-wrong','layout',node(tag('ruleLst','',tag('constr',' type="w"'))),'constr');
  const shap=(name,v)=>node(tag('shape',at(name,v)));
  cycle([31,35,138],'out-shape','layout','OutputShapeType',v=>shap('type',v),field('shape','type'),'shape',{initial:'none'});
  cycle([31,35],'primitive-shape','layout',['rect','upArrow','roundRect'],v=>shap('type',v),field('shape','type'),'shape');
  for(const [name,initial,value]of [['rot','0','22.5'],['zOrderOff','0','3'],['hideGeom','false','1'],['lkTxEntry','false','1'],['blipPhldr','false','1']]){
    good([35],'shape-'+name,'layout',shap(name,undefined),shap(name,value),[patch(field('shape',name),initial,value,{defaulted:true})]);
  }
  bad([35],'shape-order','layout',node(tag('shape','',tag('extLst')+tag('adjLst'))),'adjLst');
  const adjustments=body=>node(tag('shape',' type="upArrow"',tag('adjLst','',body)));
  const adj=v=>adjustments(tag('adj',' idx="2" val="25000"')+tag('adj',at('idx',v)+' val="5000"'));
  cycle([32,33,34],'adjust','layout',['1','4294967295'],adj,layout+'.shape[0].adjLst[0].adj[1]@idx','adj',
    {invalid:['0','-1','4294967296','1.2']});
  bad([33],'adjust-missing','layout',adj(undefined),'adj');
  bad([33],'adjust-unset','layout',adjustments(tag('adj',' idx="1"')),'adj');
  keep([34],'adjust-empty','layout',adjustments(''));
  bad([34],'adjust-order','layout',adjustments(tag('shape')),'shape');
  cycle([37],'revision','layout',['0','4294967295'],v=>algorithm('lin',at('rev',v)),field('alg','rev'),'alg',
    {initial:'0',invalid:['-1','4294967296']});
  bad([37],'alg-order','layout',algorithm('lin','',tag('extLst')+tag('param',' type="chDir" val="vert"')),'param');
  const scoped=v=>tag('layoutNode',at('chOrder',v),tag('layoutNode',' name="intake"')+tag('shape')+tag('forEach'));
  cycle([38,92],'layout-order','layout','ChildOrderType',scoped,layout+'@chOrder','layoutNode',{initial:'b'});
  keep([38],'layout-node-default','layout',node(''),{readings:['styleLbl','name','moveWith'].map(n=>raw(layout+'@'+n,'',{defaulted:true}))});
  bad([38],'layout-node-child','layout',node(tag('rule',' type="h"')),'rule');
  const branch=(name,value)=>{
    const attributes=['func','op','val','arg'].map((n,i)=>at(n,n===name?value:['var','equ','1',undefined][i])).join('');
    return node(tag('choose','',tag('if',attributes)));
  };
  const choice=layout+'.choose[0]';
  const conditional=choice+'.if[0]@';
  for(const [scope,stem,attribute,choices,initial]of [
    [[101],'function','func','FunctionType'],[[102],'comparison','op','FunctionOperator'],
    [[136,137],'variable','arg','VariableType','none'],
  ]) cycle([40,42,...scope],stem,'layout',choices,v=>branch(attribute,v),conditional+attribute,'if',{initial});
  const conditionValues=['-2147483648','2147483647','false','true','0','1','norm','rev','l','r','hang','std','init','none','one','branch','lvl','ctr','exact','rel'];
  cycle([40,135],'condition-value','layout',conditionValues,v=>branch('val',v),conditional+'val','if',
    {invalid:['2147483648','-2147483649','1.5','undefined']});
  for(const f of ['func','val','op'])bad([40],'missing-'+f,'layout',branch(f,undefined),'if');
  const when=tag('if',' func="cnt" op="gt" val="1"',tag('shape'));
  const fallback=name=>node(tag('choose','',when+tag('if',' func="var" op="equ" arg="resizeHandles" val="rel"')+tag('else',at('name',name),tag('layoutNode'))));
  direct([40,41,42],'relative-condition','layout',fallback,choice+'.else[0]@name','Count','Empty',
    {readings:[raw(choice+'@name','',{defaulted:true}),raw(conditional+'name','',{defaulted:true})]});
  keep([41],'otherwise-empty','layout',node(tag('choose','',when+tag('else'))),{readings:[raw(choice+'.else[0]@name','',{defaulted:true})]});
  bad([41],'otherwise-child','layout',node(tag('choose','',when+tag('else','',tag('varLst')))),'varLst');
  bad([42],'choose-empty','layout',node(tag('choose')),'choose');
  bad([42],'otherwise-order','layout',node(tag('choose','',tag('else')+when)),'else');
  for(const slot of ['sampData','styleData','clrData']){
    const sample=v=>tag(slot,at('useDef',v),tag('dataModel','',points('')))+node('');
    cycle([43],slot+'-default','layout',['true','false'],sample,'layout.'+slot+'[0]@useDef',slot,{initial:'false'});
    keep([43],slot+'-empty','layout',tag(slot)+node(''));
    bad([43],slot+'-wrong-child','layout',tag(slot,'',tag('ptLst'))+node(''),'ptLst');
  }
  // Check the actual story relationship host. Isolating only the ref for
  // schema validation retains its inherited namespaces and content.
  const ref=document.match(/<dgm:relIds [^<>]*r:dm="rId5"[^<>]*\/>/u)[0];
  const directionKey='layout.title[0]@val';
  const titleChange=patch(directionKey,'','Reference updated');
  // The targeted edit preserves the declaration and the authored line ending.
  assert.equal(parts.layout.split('<dgm:title val=""/>').length,2);
  assert.ok(parts.layout.includes(family==='transitional'?'?>\r\n':'?>\n'));
  const target=parts.layout.replace('<dgm:title val=""/>','<dgm:title val="Reference updated"/>');
  assert.notEqual(target,parts.layout);
  add([54,55],'ref-valid','layout',parts.layout,{reference:ref,changes:[titleChange],expected:target});
  for (const slot of ['dm','lo','qs','cs']){
    const changed=ref.replace(new RegExp(' r:'+slot+'="[^"]+"','u'),'');
    add([54,55],'ref-no-'+slot,'layout',parts.layout,{reference:changed,host:document.replace(ref,changed),
      issue:'diagram-relationship',error:'relIds',reject:[titleChange]});
  }
  const subtree=ref.replace('/>','><dgm:layoutDef/></dgm:relIds>');
  add([54,55],'ref-content','layout',parts.layout,{reference:subtree,error:'relIds',issue:'diagram-host',
    host:document.replace(ref,subtree),reject:[titleChange]});
  const foreign=ref.replace(ns,'urn:other');
  add([55],'ref-namespace','layout',parts.layout,{skipHost:true,issue:'diagram-namespace',host:document.replace(ref,foreign),reject:[titleChange]});
  const host=document.replace('uri="'+ns+'">'+ref,'uri="'+drawing+'">'+ref);
  assert.notEqual(host,document);
  add([55],'ref-host','layout',parts.layout,{reference:ref,issue:'diagram-host',host,reject:[titleChange]});

  return cases;
}
