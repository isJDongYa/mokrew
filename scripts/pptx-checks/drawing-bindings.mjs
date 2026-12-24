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
import { unzipSync,zipSync } from 'fflate';
import { a,a14,mc,xml1,utf8,ext,wrap,replace } from '../pptx-native-drawing-data.mjs';
import { sha256 as hash } from '../pptx-external-agent-roundtrip.mjs';
import { apply, cmd, drawingCopies, select, shape, slide } from './support/drawing-copies.mjs';

const { bytes, evidence, exercise, finish } = drawingCopies('drawing-bindings');
const switchProperty = (extension,operation,id,host) => cmd('setDrawingExtension',id,{extension,operation,host});


const drawing='http://schemas.microsoft.com/office/drawing/';
const native='pptx-43-native-contours-and-fills.pptx';
const references=unzipSync(bytes(native));
const guid=id=>'{6572876F-A884-4659-A365-00000000000'+id+'}';
replace(references,xml1,/<p:cNvPr id="([458])" ([^>]*)\/>/gu,(_,id,props)=>{
  const marker=(tag,fields,uri)=>ext('<a16:'+tag+' xmlns:a16="'+drawing+'2014/main" '+fields+'/>',uri);
  const identity=marker('creationId','id="'+guid(id)+'"','{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}');
  const predecessor=id==='5' ? marker('predDERef','pred="'+guid(4)+'"','urn:pred') : '';
  const endpoints=id==='8' ? marker('cxnDERefs','st="'+guid(4)+'" end="'+guid(5).toLowerCase()+'"','urn:conn') : '';
  return '<p:cNvPr id="'+id+'" '+props+'>'+wrap(identity+predecessor+endpoints)+'</p:cNvPr>';
});
function checkBindings(doc) {
  const pred=shape(doc,'5').drawingExtensions.items[0],conn=shape(doc,'8').drawingExtensions.items[0];
  assert.equal(pred.references.pred.shapeId,'4');
  assert.equal(conn.references.st.shapeId,'4');
  assert.equal(conn.references.end.shapeId,'5');
  const target=slide(doc).elements.find(item=>item.id==='8');
  assert.deepEqual(target.startConnection,{shapeId:'4',index:0});
  assert.deepEqual(target.endConnection,{shapeId:'5',index:1});
  for(const id of ['4','5','8'])assert.equal(shape(doc,id).drawingCreationId,guid(id));
  return {pred:pred.references,conn:conn.references,bounds:target.bounds};
}
exercise({file:native,name:'drawing-identities',code:'OX-073 OX-074',input:zipSync(references,{mtime:new Date(2001,0,1)}),
  prepare:doc=>{
  const details=checkBindings(doc);
  const index=()=>slide(doc).elements.findIndex(element=>element.id==='8');
  const old=index();assert(old>0);
  apply(doc,cmd('reorderShape','8',{position:0}),()=>{assert.equal(index(),old);checkBindings(doc)},()=>{assert.equal(index(),0);checkBindings(doc)});
  return {...details,old};
}, verify:(doc,data)=>{
  assert.equal(slide(doc).elements[0].id,'8');
  assert.deepEqual(checkBindings(doc).bounds,data.bounds);
}, check:pkg=>{
  assert(utf8(pkg[xml1]).includes('end="'+guid(5).toLowerCase()+'"'));
  assert(utf8(pkg[xml1]).includes('pred="'+guid(4)+'"'));
},onlySlide:true});
const diagramFile='pptx-66-smartart-split-picture-relationships.pptx';
const diagramPath='ppt/diagrams/data1.xml';
const diagramMarker=(name,body,uri,stamp='2010/diagram')=>ext('<d:'+name+' xmlns:d="'+drawing+stamp+'" '+body,uri);
function diagramInput(val){
  const pkg=unzipSync(bytes(diagramFile));
  const color=diagramMarker('recolorImg',val+'/>','{C62137D5-CB1D-491B-B009-E17868A290BF}');
  const id=diagramMarker('cNvPr','id="731" name="Source diagram"/>','{E40237B7-FDA0-4F09-8148-C483321AD2D9}');
  const num=diagramMarker('autoBuNodeInfoLst','><d:autoBuNodeInfo lvl="0" ptType="sibTrans"><d:buPr prefix="Step " leadZeros="1"><a:buAutoNum type="arabicPeriod" startAt="2"/></d:buPr></d:autoBuNodeInfo></d:autoBuNodeInfoLst>','urn:numbering','2016/11/diagram');
  const list=diagramMarker('lstStyle','><a:defPPr algn="l" marL="42"/><a:lvl1pPr algn="r"><a:defRPr sz="1200" b="1"/></a:lvl1pPr></d:lstStyle>','urn:list','2016/12/diagram');
  const format=diagramMarker('spPr','bwMode="gray"><a:solidFill><a:srgbClr val="00A4AA"/></a:solidFill></d:spPr>','urn:style','2016/12/diagram');
  replace(pkg,diagramPath,'</dgm:extLst></dgm:dataModel>',id+color+num+list+format+'</dgm:extLst></dgm:dataModel>');
  return zipSync(pkg,{mtime:new Date(2001,0,1)});
}
const diagram=doc=>slide(doc).elements.find(i=>i.id==='31').diagram;
const image=doc=>diagram(doc).drawing.find(i=>i.text==='Pressure log');
const preview=doc=>hash(doc.preview({view:'pptx-agent-page',selector:{page:1,width:576}}).bytes);
for(const tint of [false,true]) {
  const label=tint?'recolor':'natural';
  function verifyDiagram(doc,changed){
    const view=select(doc,'diagram',{shapeId:'31'}),props=view.extensionProperties;
    assert.equal(props.identity.id,'731');assert.equal(props.identity.name,'Source diagram');
    assert.deepEqual(props.autoNumber,[{level:0,transition:'sibTrans',bullet:'buAutoNum',type:'arabicPeriod',startAt:'2',prefix:'Step ',leadZeros:true}]);
    assert.deepEqual(props.listStyle,[{level:0,algn:'r',marL:'42',sz:'1200',b:'1'}]);
    assert.equal(props.shapeStyle.fill.toUpperCase(),'#00A4AA');
    assert.equal(props.shapeStyle.bwMode,'gray');assert.equal(props.recolorImages,tint);
    assert.equal(image(doc).fill.diagramTint,tint?slide(doc).theme.colors[slide(doc).theme.colorMap.accent1]:undefined);
    const labels=changed ? ['Pressure log','Review','Compare sensors','Confirm intake'] : ['Pressure log','Compare sensors','Confirm intake'];
    assert.deepEqual(view.nodes.items.map(i=>i.text),labels);
    const ids=view.nodes.items.map(i=>i.id),x=[];
    for(const node of view.nodes.items){
      const cached=diagram(doc).drawing.find(s=>s.diagramModelId===node.drawingIds[0]);
      assert.equal(cached.text,node.text);x.push(cached.bounds.x);
      assert(view.connections.items.some(edge=>edge.type==='presOf'&&edge.sourceId===node.id&&edge.destinationId===cached.diagramModelId));
    }
    assert.deepEqual(x,[...new Set(x)].sort((a,b)=>a-b));
    return {ids,x,props};
  }
  exercise({file:diagramFile,name:'diagram-'+label,code:'OX-047 OX-048 OX-078 OX-088 OX-089',input:diagramInput(tint?'val="true"':''),
  prepare:doc=>{
    const initial=verifyDiagram(doc,false),oldImage=preview(doc);
    apply(doc,cmd('insertDiagramNode','31',{nodeId:initial.ids[1],position:'before',text:'Review'}),
      ()=>verifyDiagram(doc,false),()=>verifyDiagram(doc,true));
    return {initial,oldImage,updated:preview(doc),picture:image(doc).fill.resourceId};
  }, verify:(doc,info)=>{
    const {ids,props}=verifyDiagram(doc,true);
    assert.deepEqual(ids.filter((_,i)=>i!==1),info.initial.ids);
    assert.deepEqual(props,info.initial.props);assert.equal(image(doc).fill.resourceId,info.picture);
    assert.equal(preview(doc),info.updated);
  }, check:(pkg,source,info)=>{
    assert.deepEqual(pkg[info.picture],source[info.picture]);
    for(const name of ['cNvPr','autoBuNodeInfoLst','recolorImg','lstStyle','spPr'])
      assert.equal(utf8(pkg[diagramPath]).split('<d:'+name+' ').length,2);
  }});
}
for(const field of ['oldImage','updated'])assert.notEqual(evidence.files.at(-1).data[field],evidence.files.at(-2).data[field]);
const inkFile='pptx-68-editable-ink-and-show-annotations.pptx',inkPath='ppt/ink/oldInk.xml';
const role='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const packageRels='http://schemas.openxmlformats.org/package/2006/relationships';
const inkData=unzipSync(bytes(inkFile));
const annotation='<annotationXML><emma:emma xmlns:emma="http://www.w3.org/2003/04/emma" version="1.0"><emma:interpretation emma:mode="ink"><ctx:context xmlns:ctx="http://schemas.microsoft.com/ink/2010/main" type="inkDrawing" semanticType="underline"><ctx:property type="'+guid(4)+'">1234</ctx:property></ctx:context></emma:interpretation></emma:emma></annotationXML>';
replace(inkData,inkPath,/<trace xml:id="sluice".*?<\/trace>/u,original=>'<traceGroup xml:id="source">'+annotation+original+'</traceGroup>');
const lookup=(doc,id,kind,page=1)=>select(doc,'shape',{shapeId:id,page}).shape.drawingExtensions?.items.find(e=>e.kind===kind);
const originalInk=doc=>slide(doc).elements.find(i=>i.id==='70').ink;
exercise({file:inkFile,name:'recognition-context',code:'OX-051',input:zipSync(inkData,{mtime:new Date(2001,0,1)}),
  prepare:doc=>{
  const before=lookup(doc,'70','context');
  assert.equal(before.attributes.semanticType,'underline');
  assert.equal(before.attributes.type,'inkDrawing');
  assert.deepEqual(before.children,['property']);
  const traces=originalInk(doc).traces;assert.equal(traces.length,3);
  apply(doc,switchProperty('context','remove','70','traceGroup'),()=>assert.deepEqual(lookup(doc,'70','context'),before),
    ()=>assert.equal(lookup(doc,'70','context'),undefined));
  return {before,traces:traces.map(t=>t.id),points:hash(JSON.stringify(traces))};
}, verify:(doc,data)=>{
  assert.equal(lookup(doc,'70','context'),undefined);
  assert.equal(hash(JSON.stringify(originalInk(doc).traces)),data.points);
  assert(!JSON.stringify(originalInk(doc).ast).includes('underline'));
}, check:(pkg,source)=>{
  assert(!utf8(pkg[inkPath]).includes('annotationXML'));
  assert(utf8(pkg[inkPath]).includes('xml:id="source"'));
  for(const path in source)if(path!==inkPath)assert.deepEqual(pkg[path],source[path]);
}});
const actions=unzipSync(bytes(inkFile));
const actionNs='http://schemas.microsoft.com/office/powerpoint/2014/inkAction';
const actionPath='ppt/ink/actions.xml';
actions[actionPath]=Buffer.from('<ia:actions xmlns:ia="'+actionNs+'" xmlns:i="http://www.w3.org/2003/InkML" xml:id="pass1" lengthUnit="mm" timeUnit="ms"><ia:action type="add" startTime="420"><ia:actionData name="stroke"><i:trace>2 4, 6 10</i:trace></ia:actionData></ia:action></ia:actions>');
replace(actions,'ppt/slides/_rels/slide1.xml.rels','</Relationships>','<Relationship Id="rInkActions" Target="../ink/actions.xml" Type="'+role+'/customXml"/></Relationships>');
replace(actions,xml1,'<mc:Choice Requires="p14">','<mc:Choice xmlns:ia="'+actionNs+'" Requires="p14 ia">');
replace(actions,xml1,'r:id="rIdAuthoredInk"','r:id="rInkActions"');
exercise({file:inkFile,name:'action-fallback',code:'OX-058',input:zipSync(actions,{mtime:new Date(2001,0,1)}),
  prepare:doc=>{
  const before=lookup(doc,'70','actions');
  assert.equal(before.attributes.relationshipId,'rInkActions');
  assert.equal(before.attributes.lengthUnit,'mm');assert.equal(before.attributes.timeUnit,'ms');
  assert.equal(before.attributes.type,'add');assert.equal(before.attributes.startTime,'420');
  assert.deepEqual(before.children,['action']);
  const raster=preview(doc),resource=shape(doc,'70').resourceId;
  assert.equal(resource,'ppt/media/oldInk.png');
  apply(doc,switchProperty('actions','remove','70'),()=>assert.deepEqual(lookup(doc,'70','actions'),before),
    ()=>assert.equal(lookup(doc,'70','actions'),undefined));
  return {before,raster,resource};
}, verify:(doc,data)=>{
  assert.equal(shape(doc,'70').resourceId,data.resource);assert.equal(preview(doc),data.raster);
  assert.equal(lookup(doc,'70','actions'),undefined);
}, check:(pkg,source)=>{
  assert(!utf8(pkg[xml1]).includes('rInkActions'));
  assert(utf8(pkg[xml1]).includes('rIdAuthoredInkPreview'));
  assert.deepEqual(pkg[actionPath],source[actionPath]);
},onlySlide:true});
const part=(prefix,ns,id)=>'<'+prefix+':contentPart xmlns:'+prefix+'="'+ns+'" bwMode="gray" r:id="'+id+'">'+
  '<'+prefix+':nvContentPartPr><'+prefix+':cNvPr id="72" name="Stroke layer"/><'+prefix+':cNvContentPartPr/></'+prefix+':nvContentPartPr>'+
  '<'+prefix+':xfrm><a:off x="24000" y="81000"/><a:ext cx="770000" cy="620000"/></'+prefix+':xfrm></'+prefix+':contentPart>';
const gvml=unzipSync(bytes(inkFile));
const backup=prefix=>'<'+prefix+':sp><'+prefix+':nvSpPr><'+prefix+':cNvPr id="73" name="Stored fallback"/><'+prefix+':cNvSpPr/></'+prefix+':nvSpPr><'+prefix+':spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></'+prefix+':spPr></'+prefix+':sp>';
const group=prefix=>'<'+prefix+':grpSp><'+prefix+':nvGrpSpPr><'+prefix+':cNvPr id="71" name="Native canvas"/><'+prefix+':cNvGrpSpPr/></'+prefix+':nvGrpSpPr><'+prefix+':grpSpPr/>';
const canvasUri='{42C33886-CC25-47f2-ACA8-312CCD89CECE}';
const frame='<p:graphicFrame xmlns:a="'+a+'" xmlns:mc="'+mc+'" xmlns:r="'+role+'" xmlns:a14="'+a14+'">'+
  '<p:nvGraphicFramePr><p:cNvPr id="81" name="Drawing canvas"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>'+
  '<p:xfrm><a:off x="132000" y="312000"/><a:ext cx="1260000" cy="924000"/></p:xfrm><a:graphic><a:graphicData uri="'+a+'">'+group('a')+
  '<mc:AlternateContent><mc:Choice Requires="a14">'+part('a14',a14,'rIdAuthoredInk')+'</mc:Choice><mc:Fallback>'+backup('a')+'</mc:Fallback></mc:AlternateContent>'+
  wrap(ext('<a14:isCanvas val="1"/>',canvasUri)+ext('<qa:unrelated xmlns:qa="urn:qa" val="retain"/>','urn:keep'))+
  '</a:grpSp></a:graphicData></a:graphic></p:graphicFrame>';
replace(gvml,xml1,'</p:spTree>',frame+'</p:spTree>');
function contentDetails(item,host) {
  assert.equal(item.host,host);
  assert.deepEqual(item.attributes,{relationshipId:'rIdAuthoredInk',bwMode:'gray',id:'72',name:'Stroke layer',x:'24000',y:'81000',cx:'770000',cy:'620000'});
  assert.deepEqual(item.children,['nvContentPartPr','xfrm']);
}
exercise({file:inkFile,name:'gvml-canvas',code:'OX-002 OX-009',input:zipSync(gvml,{mtime:new Date(2001,0,1)}),
  prepare:doc=>{
  const before=lookup(doc,'81','contentPart'),canvas=lookup(doc,'81','isCanvas');
  contentDetails(before,'gvml');assert.equal(canvas.attributes.val,'1');
  const first=()=>{assert.equal(lookup(doc,'81','isCanvas'),undefined);contentDetails(lookup(doc,'81','contentPart'),'gvml')};
  apply(doc,switchProperty('isCanvas','remove','81'),()=>assert.deepEqual(lookup(doc,'81','isCanvas'),canvas),first);
  apply(doc,switchProperty('contentPart','remove','81'),first,()=>assert.equal(lookup(doc,'81','contentPart'),undefined));
  return {before,canvas,other:hash(JSON.stringify(originalInk(doc).traces))};
}, verify:(doc,data)=>{
  assert.equal(lookup(doc,'81','contentPart'),undefined);assert.equal(lookup(doc,'81','isCanvas'),undefined);
  assert.equal(hash(JSON.stringify(originalInk(doc).traces)),data.other);
}, check:(pkg,source)=>{
  const xml=utf8(pkg[xml1]);
  assert(!xml.includes('a14:isCanvas')&&!xml.includes('a14:contentPart'));
  for(const kept of ['Stored fallback','qa:unrelated','p:contentPart','Native canvas'])assert(xml.includes(kept));
  assert.deepEqual(pkg[inkPath],source[inkPath]);
},onlySlide:true});
const chartFile='pptx-31-native-chart-workbooks-and-series-ranges.pptx';
const chart=unzipSync(bytes(chartFile)),chartPath='ppt/charts/chart1.xml',overlay='ppt/drawings/drawing1.xml';
const c='http://schemas.openxmlformats.org/drawingml/2006/chart';
const cdr14=drawing+'2010/chartDrawing';
replace(chart,chartPath,'</c:chartSpace>','<c:userShapes r:id="rChartDrawing"/></c:chartSpace>');
replace(chart,'ppt/charts/_rels/chart1.xml.rels','</Relationships>','<Relationship Id="rChartDrawing" Type="'+role+'/chartUserShapes" Target="../drawings/drawing1.xml"/></Relationships>');
replace(chart,'[Content_Types].xml','</Types>','<Override PartName="/'+overlay+'" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chartshapes+xml"/><Override PartName="/'+inkPath+'" ContentType="application/inkml+xml"/></Types>');
chart[inkPath]=inkData[inkPath];
chart['ppt/drawings/_rels/drawing1.xml.rels']=Buffer.from('<Relationships xmlns="'+packageRels+'"><Relationship Id="rIdAuthoredInk" Type="'+role+'/customXml" Target="../ink/oldInk.xml"/></Relationships>');
chart[overlay]=Buffer.from('<c:userShapes xmlns:c="'+c+'" xmlns:cdr="'+c+'Drawing" xmlns:cdr14="'+cdr14+'" xmlns:a="'+a+'" xmlns:mc="'+mc+'" xmlns:r="'+role+'">'+
  '<cdr:relSizeAnchor><cdr:from><cdr:x>0.2</cdr:x><cdr:y>0.1</cdr:y></cdr:from><cdr:to><cdr:x>0.8</cdr:x><cdr:y>0.5</cdr:y></cdr:to>'+
  group('cdr')+backup('cdr')+part('cdr14',cdr14,'rIdAuthoredInk')+'</cdr:grpSp></cdr:relSizeAnchor></c:userShapes>');
const chartElement=doc=>slide(doc,2).elements.find(item=>item.id==='6');
exercise({file:chartFile,name:'chart-strokes',code:'OX-015',input:zipSync(chart,{mtime:new Date(2001,0,1)}),
  prepare:doc=>{
  const before=lookup(doc,'6','contentPart',2);
  contentDetails(before,'chartDrawing');
  const anchors=chartElement(doc).userShapes.anchors;assert.equal(anchors.length,1);
  assert.equal(anchors[0].element.members[0].name,'Stored fallback');
  apply(doc,{...switchProperty('contentPart','remove','6','chartDrawing'),slideId:'257'},
    ()=>assert.deepEqual(lookup(doc,'6','contentPart',2),before),()=>assert.equal(lookup(doc,'6','contentPart',2),undefined));
  return {before,anchors};
}, verify:(doc,data)=>{
  assert.equal(lookup(doc,'6','contentPart',2),undefined);
  assert.deepEqual(chartElement(doc).userShapes.anchors,data.anchors);
}, check:(pkg,source)=>{
  const xml=utf8(pkg[overlay]);
  assert(!xml.includes('cdr14:contentPart'));assert(xml.includes('Stored fallback'));
  for(const path in source)if(path!==overlay)assert.deepEqual(pkg[path],source[path]);
}});
assert.equal(evidence.files.length,7);
finish();
