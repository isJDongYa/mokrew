import assert from 'node:assert/strict';
import {test} from 'node:test';
import {readFileSync,readdirSync,writeFileSync} from 'node:fs';
import {join,dirname,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {createHash} from 'node:crypto';
import {spawnSync} from 'node:child_process';
import {strFromU8 as text,strToU8 as xml,unzipSync,zipSync} from 'fflate';
const dist=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const {createXlsxDocumentSession:open}=await import(pathToFileURL(join(dist,'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')));

const root=process.argv[2]??process.env.MOKREW_XLSX_FIXTURES;
assert.ok(root,'Supply an XLSX fixture directory and, optionally, the sibling PPTX directory.');
const ppt=process.argv[3]??join(dirname(root),'pptx');
const xlsx='xlsx-91-drawing-sources.xlsx',diagram='pptx-60-smartart-process-and-hierarchy.pptx';
const modern='pptx-79-chart-compatibility-and-secondary-axis.pptx';
const native=readFileSync(join(root,xlsx));
const graph=unzipSync(readFileSync(join(ppt,diagram))),chart=unzipSync(readFileSync(join(ppt,modern)));
const sheet='workbook:sheet:2',drawing='xl/drawings/drawing2.xml',relations='xl/drawings/_rels/drawing2.xml.rels';
const chartPart='xl/charts/survey-extended.xml',style='xl/charts/releaseStyle.xml',colors='xl/charts/releaseColors.xml';
const styleLinks='xl/charts/_rels/chart1.xml.rels';
const mc='http://schemas.openxmlformats.org/markup-compatibility/2006';
const r='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const dgm='http://schemas.openxmlformats.org/drawingml/2006/diagram';
const cx='http://schemas.microsoft.com/office/drawing/2014/chartex';
const ex='http://schemas.microsoft.com/office/2014/relationships/chartEx';
const diagramDrawing='http://schemas.microsoft.com/office/2007/relationships/diagramDrawing';
const typeFile='[Content_Types].xml';
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const rel=(id,role,target)=>`<Relationship Id="${id}" Type="${role}" Target="${target}"/>`;
function change(pkg,part,from,to){
  const before=text(pkg[part]),after=before.replace(from,to);
  assert.notEqual(before,after,String(from));
  pkg[part]=xml(after);
}
const append=(pkg,path,tag,insert)=>change(pkg,path,'</'+tag+'>',insert+'</'+tag+'>');
const addPart=(pkg,path,bytes,type)=>{
  pkg[path]=bytes;
  append(pkg,typeFile,'Types',`<Override PartName="/${path}" ContentType="${type}"/>`);
};
const dataPart=n=>'xl/network/record'+n+'.xml';
const roleMap=[
  ['dm','data','diagramData','Data'],['cs','colors','diagramColors','Colors'],
  ['lo','layout','diagramLayout','Layout'],['qs','quickStyle','diagramQuickStyle','Style'],
];
const anchor=(content,col=20)=>`<xdr:oneCellAnchor><xdr:from><xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>3</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="1905000" cy="1714500"/>${content}<xdr:clientData/></xdr:oneCellAnchor>`;
const frame=(id,name,uri,ref)=>`<xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="${id}" name="${name}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm/><a:graphic><a:graphicData uri="${uri}">${ref}</a:graphicData></a:graphic></xdr:graphicFrame>`;
function network(n=1,image=false){
  const pkg=unzipSync(native);
  for(const [ref,name,role,mime] of roleMap){
    const path=ref==='dm'?dataPart(n):'xl/network/'+name+n+'.xml';
    addPart(pkg,path,graph['ppt/diagrams/'+name+n+'.xml'],'application/vnd.openxmlformats-officedocument.drawingml.diagram'+mime+'+xml');
    append(pkg,relations,'Relationships',rel('ref'+ref,r+'/'+role,'../'+path.slice(3)));
  }
  addPart(pkg,'xl/network/result.xml',graph['ppt/diagrams/drawing'+n+'.xml'],'application/vnd.ms-office.drawingml.diagramDrawing+xml');
  append(pkg,relations,'Relationships',rel(n===1?'rId9':'rId8',diagramDrawing,'../network/result.xml'));
  if(image){
    change(pkg,dataPart(n),'<dgm:bg/>',`<dgm:bg><a:blipFill><a:blip xmlns:r="${r}" r:embed="resource"/><a:stretch><a:fillRect/></a:stretch></a:blipFill></dgm:bg>`);
    pkg['xl/network/_rels/record'+n+'.xml.rels']=xml('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+rel('resource',r+'/image','../media/image1.png')+'</Relationships>');
  }
  const ids=`<dgm:relIds xmlns:dgm="${dgm}" r:dm="refdm" r:lo="reflo" r:cs="refcs" r:qs="refqs"/>`;
  append(pkg,drawing,'xdr:wsDr',anchor(frame(9,'Network',dgm,ids)));
  return pkg;
}
function extended(wrapper='object'){
  const pkg=unzipSync(native);
  addPart(pkg,chartPart,chart['ppt/slides/charts/survey-extended.xml'],'application/vnd.ms-office.chartex+xml');
  append(pkg,relations,'Relationships',rel('rModern',ex,'../charts/survey-extended.xml'));
  const current=frame(7,'Modern',cx,`<cx:chart xmlns:cx="${cx}" r:id="rModern"/>`);
  const backup=frame(7,'Classic','http://schemas.openxmlformats.org/drawingml/2006/chart','<c:chart r:id="rIdChart1"/>');
  const pair=(a,b)=>`<mc:AlternateContent xmlns:mc="${mc}"><mc:Choice xmlns:cx="${cx}" Requires="cx">${a}</mc:Choice><mc:Fallback>${b}</mc:Fallback></mc:AlternateContent>`;
  append(pkg,drawing,'xdr:wsDr',wrapper==='anchor'?pair(anchor(current),anchor(backup)):
    anchor(wrapper==='object'?pair(current,backup):current));
  return pkg;
}
const agent=(b,scope,extra={})=>b.readWorkbookView({view:'xlsx-agent-ast',selector:{scope,sheetId:sheet,limit:100,...extra}}).xlsx;
const grid=b=>b.ast().worksheets.get(sheet);
const object=(b,index=1)=>grid(b).drawings[index];
const detail=(b,index=1,offset=0)=>agent(b,'object',{query:object(b,index).id,offset});
function start(t,pkg,strict=false){
  const b=open(xlsx,zipSync(pkg));
  t.after(()=>b.close());
  if(strict)b.apply({kind:'document.setConformance',conformance:'strict'});
  assert.equal(grid(b).opaqueSource,undefined,JSON.stringify(b.ast().parseDiagnostics));
  return b;
}
const edit=b=>b.apply({kind:'sheet.setDrawingAlternativeText',sheetId:sheet,drawingId:object(b,0).id,alt:'Recorded observation'});
function checkEdit(b,verify,guard){
  const original=unzipSync(b.serialize()),full=unzipSync(b.compile({mode:'full'}).bytes);
  verify(b);
  edit(b);
  verify(b);
  assert.equal(object(b,0).alt,'Recorded observation');
  assert.ok(b.undo());assert.ok(b.redo());
  for(const mode of ['incremental','full']){
    const result=b.compile({mode}).bytes;
    const parts=unzipSync(result),baseline=mode==='full'?full:original;
    for(const key in baseline)if(guard(key))assert.equal(hash(parts[key]),hash(baseline[key]),key);
    const reopened=open(xlsx,result);
    try{
      assert.equal(object(reopened,0).alt,'Recorded observation');
      verify(reopened);
    }finally{reopened.close()}
  }
  assert.equal(b.state().legacyFallbackCount,0);
}

for(const strict of [false,true]){
  const family=strict?'Strict':'Transitional';
  for(const [n,image] of [[1,false],[1,true],[2,false]])test('S-46 '+family+' native diagram '+n+(image?' plus image':''),t=>{
    const b=start(t,network(n,image),strict);
    if(!image)for(const path of Object.values(object(b).diagram.parts).filter(p=>p!=='xl/network/result.xml'))
      validateDiagramSource(family,unzipSync(b.serialize())[path],path);

    const verify=doc=>{
      const d=object(doc);
      assert.equal(d.kind,'diagram',JSON.stringify(d.resourceDiagnostic));
      const graph=d.diagram;
      assert.equal(graph.parts.data,dataPart(n));
      assert.equal(graph.parts.layout,'xl/network/layout'+n+'.xml');
      assert.equal(graph.parts.colors,'xl/network/colors'+n+'.xml');
      assert.equal(graph.parts.quickStyle,'xl/network/quickStyle'+n+'.xml');
      assert.deepEqual(graph.relationships,{data:'refdm',layout:'reflo',quickStyle:'refqs',colors:'refcs',drawing:n===1?'rId9':'rId8'});
      assert.deepEqual([graph.nodes.length,graph.connections.length,graph.shapes.length],n===1?[18,14,4]:[73,71,23]);
      assert.equal(graph.nodes.filter(pt=>pt.type==='document').length,1);
      assert.ok(graph.nodes.some(pt=>pt.text));
      assert.equal(graph.parts.drawing,'xl/network/result.xml');
      assert.equal(graph.resources.length,image?1:0);
      if(image)assert.equal(graph.resources[0].part,'xl/media/image1.png');
      const ids=new Set(graph.nodes.map(node=>node.id));
      for(const line of graph.connections)assert.ok(ids.has(line.sourceId)&&ids.has(line.destinationId));
      const info=detail(doc);
      assert.equal(info.diagram.nodeCount,graph.nodes.length);
      const items=[...info.items,...(info.nextOffset===undefined?[]:detail(doc,1,info.nextOffset).items)];
      assert.equal(items.filter(i=>i.kind==='point').length,graph.nodes.length);
      assert.equal(items.filter(i=>i.kind==='connection').length,graph.connections.length);
    };
    checkEdit(b,verify,key=>key.startsWith('xl/network/')||key==='xl/media/image1.png'||key===relations);
  });
  for(const wrapper of ['none','object','anchor'])test('S-52 '+family+' ChartEx '+wrapper+(strict&&wrapper==='none'?' rejects unwrapped migration atomically':' preserves binding'),t=>{
    if(strict&&wrapper==='none'){
      // Strict's graphicData wildcard requires a declaration. A bare cx:chart
      // cannot be validated by the Office schemas. Do not strip it to pass.
      const b=start(t,extended(wrapper));
      const before=hash(b.serialize());
      assert.throws(()=>b.apply({kind:'document.setConformance',conformance:'strict'}),e=>
        e.code==='XLSX_CONFORMANCE_UNSUPPORTED'&&e.issues.some(i=>i.part===drawing&&i.detail.includes('chartex')));
      assert.equal(hash(b.serialize()),before);
      return;
    }
    const b=start(t,extended(wrapper),strict);
    checkEdit(b,doc=>{
      const d=object(doc);
      assert.equal(d.chart?.format,'chartex',JSON.stringify(d.resourceDiagnostic));
      assert.equal(d.chartPartPath,chartPart);
      assert.equal(d.relationshipId,'rModern');
      assert.deepEqual(detail(doc).items.map(item=>item.dataId),['1','2']);
      assert.deepEqual(d.chart.plots.map(p=>p.series[0].values),[[12,28,36,24],[12,40,76,100]]);
      if(wrapper!=='none')assert.deepEqual(d.compatibility,{wrapper,selected:'choice',fallback:{kind:'chart',relationshipId:'rIdChart1',partPath:'xl/charts/chart1.xml'}});
    },key=>key.startsWith('xl/charts/')||key===relations);
  });
}

for(const [name,path,from,to] of [
  ['wrong role',relations,'/diagramData"','/image"'],
  ['missing relationship',drawing,' r:dm="refdm"',''],
  ['wrong content type',typeFile,'diagramColors+xml','diagramData+xml'],
  ['wrong root namespace','xl/network/colors1.xml','drawingml/2006/diagram','drawingml/2006/alien'],
  ['dangling source',dataPart(1),/srcId="[^"]+"/u,'srcId="333"'],
  ['dangling transition',dataPart(1),/parTransId="[^"]+"/u,'parTransId="444"'],
  ['negative order',dataPart(1),/srcOrd="\d+"/u,'srcOrd="-1"'],
  ['repeated point',dataPart(1),/(<dgm:pt modelId=")([^"]+)("[\s\S]*?<dgm:pt modelId=")[^"]+/u,'$1$2$3$2'],
  ['layout hint owned by different part',dataPart(1),'relId="rId9"','relId="resource"'],
  ['unknown visual point','xl/network/result.xml',/modelId="[^"]+"/u,'modelId="54"'],
  ['image owned by different part',dataPart(1),'r:embed="resource"','r:embed="reflo"'],
])test('S-46 rejects '+name+' without losing the worksheet',t=>{
  const pkg=network(1,true);
  change(pkg,path,from,to);
  const b=start(t,pkg);
  const d=object(b);
  assert.equal(d.diagram,undefined);
  assert.equal(d.resourceDiagnostic?.code,'XLSX_DIAGRAM_REFERENCE');
  assert.equal(object(b,0).chart.format,'classic');
});
for(const [name,path,from,to] of [
  ['unknown requirement',drawing,'Requires="cx"','Requires="cx future" xmlns:future="urn:future"'],
  ['wrong relationship',relations,'/relationships/chartEx"','/relationships/chart"'],
  ['wrong MIME',typeFile,'chartex+xml','chart+xml'],
  ['unknown vocabulary',chartPart,cx,'urn:future'],
  ['missing series data',chartPart,'dataId val="1"','dataId val="9"'],
  ['incorrect series owner',chartPart,'layoutId="clusteredColumn"','layoutId="clusteredColumn" ownerIdx="2"'],
  ['unresolved axis',chartPart,'<cx:dataId val="1"/>','<cx:dataId val="1"/><cx:axisId>445</cx:axisId>'],
  ['duplicate data ID',chartPart,'cx:data id="2"','cx:data id="1"'],
])test('S-52 uses the classic fallback for '+name,t=>{
  const pkg=extended('anchor');
  change(pkg,path,from,to);
  const b=start(t,pkg);
  const verify=doc=>{
    const d=object(doc);
    assert.equal(d.resourceDiagnostic?.code,'XLSX_CHARTEX_REFERENCE');
    assert.equal(d.compatibility?.selected,'fallback');
    assert.equal(d.relationshipId,'rIdChart1');
    assert.equal(d.chart?.format,'classic');
  };
  if(name==='missing series data')checkEdit(b,verify,key=>key===chartPart||key===relations);
  else verify(b);
});
test('S-52 invalid fallback is diagnosed even when primary is valid',t=>{
  const pkg=extended();
  change(pkg,drawing,/(<mc:Fallback>[\s\S]*?<c:chart r:id=")rIdChart1/u,'$1rModern');
  const d=object(start(t,pkg));
  assert.equal(d.resourceDiagnostic?.code,'XLSX_CHARTEX_REFERENCE');
  assert.equal(d.compatibility?.selected,'choice');
  assert.equal(d.chart.format,'chartex');
});

const stylePrefix=year=>'http://schemas.microsoft.com/office/'+year+'/relationships/';
for(const [name,path,from,to] of [
  ['MIME',typeFile,'chartstyle+xml','broken+xml'],
  ['namespace',style,'drawing/2012/chartStyle','drawing/2015/chartStyle'],
  ['mixed aliases',styleLinks,'</Relationships>',rel('other',stylePrefix(2011)+'chartStyle','releaseStyle.xml')+'</Relationships>'],
  ['external target',styleLinks,'Target="releaseStyle.xml"','TargetMode="External" Target="https://example.invalid/releaseStyle.xml"'],
  ['wrong role',styleLinks,'Target="releaseStyle.xml"','Target="releaseColors.xml"'],
])test('S-52 isolates invalid chart style '+name,t=>{
  const pkg=unzipSync(native);
  change(pkg,path,from,to);
  const d=object(start(t,pkg),0);
  assert.equal(d.resourceDiagnostic?.code,'XLSX_CHART_STYLE_REFERENCE');
  assert.equal(d.chart.chartStyle,undefined);
  assert.equal(d.chart.colorStyle.id,72);
});
for(const strict of [false,true])test('S-52 original chart style and colors '+(strict?'Strict':'Transitional'),t=>{
  const b=start(t,unzipSync(native),strict);
  checkEdit(b,doc=>{
    const d=object(doc,0);
    const {chartStyle,colorStyle}=d.chart;
    assert.equal(chartStyle.relationshipType,stylePrefix(2012)+'chartStyle');
    assert.equal(colorStyle.relationshipType,stylePrefix(2012)+'chartColorStyle');
    assert.deepEqual([chartStyle.relationshipId,chartStyle.part,chartStyle.id],['rIdClassicStyle',style,371]);
    assert.deepEqual([colorStyle.relationshipId,colorStyle.part,colorStyle.id],['rIdClassicColors',colors,72]);
    assert.equal(chartStyle.components.find(item=>item.name==='dataPoint').fillIndex,2);
    assert.deepEqual(colorStyle.colors.map(c=>c.value),['8A61AD','3F9577']);
    assert.deepEqual(colorStyle.variations,[[{kind:'lumMod',value:'95000'}]]);
    const current=detail(doc,0);
    assert.equal(current.chart.chartStyle.id,371);
    assert.equal(current.chart.colorStyle.id,72);
  },key=>key.startsWith('xl/charts/')||key===relations);
});


const replay=process.env.MOKREW_EXTERNAL_CHART_REPLAYS;
const report={sources:[join(root,xlsx),join(ppt,diagram),join(ppt,modern)].map(path=>({
  fixture:path.split('/').at(-1),sha256:hash(readFileSync(path))})),external:[],schemas:[]};
if(replay)test('S-52 replays actual External 2011 relationships without normalizing them',()=>{
  for(const file of readdirSync(replay).sort().filter(name=>name.endsWith('.xlsx'))){
    const source=readFileSync(join(replay,file)),parts=unzipSync(source);
    if(!parts[styleLinks]||!text(parts[styleLinks]).includes(stylePrefix(2011)+'chartStyle'))continue;
    const b=open(file,source);
    try{
      const find=doc=>[...doc.ast().worksheets.values()].flatMap(s=>s.drawings.map(d=>({s,d}))).find(({d})=>d.chartPartPath==='xl/charts/chart1.xml');
      const {s,d}=find(b);
      const links=[styleLinks,d.chart.chartStyle.part,d.chart.colorStyle.part];
      assert.equal(d.chart.builtInStyle,2);
      assert.deepEqual(d.chart.styleChoice,{choice:102,fallback:2,selected:'choice'});
      const verify=doc=>{
        const {d:obj}=find(doc);
        const {chartStyle:a,colorStyle:c}=obj.chart;
        assert.equal(a.relationshipType,stylePrefix(2011)+'chartStyle');
        assert.equal(c.relationshipType,stylePrefix(2011)+'chartColorStyle');
        assert.deepEqual([a.id,c.id,a.relationshipId,c.relationshipId],[10002,10,'rId1','rId2']);
        assert.deepEqual(c.colors.map(x=>x.value),[1,2,3,4,5,6].map(i=>'accent'+i));
        assert.equal(obj.alt,'Replay');
        assert.equal(obj.chart.builtInStyle,38);
        assert.deepEqual(obj.chart.styleChoice,{choice:138,fallback:38,selected:'choice'});
        assert.equal(obj.id,d.id);
      };
      b.apply({kind:'sheet.setDrawingAlternativeText',sheetId:s.id,drawingId:d.id,alt:'Replay'});
      b.apply({kind:'sheet.setChartElements',sheetId:s.id,drawingId:d.id,builtInStyle:38});
      verify(b);
      for(const mode of ['incremental','full']){
        const result=b.compile({mode}).bytes;
        const after=unzipSync(result);
        const values=[...text(after[d.chartPartPath]).matchAll(/:style val="(\d+)"/gu)].map(m=>m[1]);
        assert.deepEqual(values,['138','38']);
        // The full compiler normalizes CRLF in the XML declaration to LF.
        const digest=part=>mode==='incremental'?hash(part):hash(text(part).replaceAll('\r\n','\n'));
        for(const path of links)assert.equal(digest(after[path]),digest(parts[path]),file+' '+mode+' '+path);
        const reopened=open(file,result);
        try{verify(reopened)}finally{reopened.close()}
      }
      report.external.push({file,sha256:hash(source),paths:links.map(path=>({path,sha256:hash(parts[path])}))});
    }finally{b.close()}
  }
  assert.ok(report.external.length>0);
});

const schemas=[['ECMA-376',process.env.MOKREW_XLSX_SCHEMA_ROOT],['2026-XSD',process.env.MOKREW_XLSX_2026_SCHEMA_ROOT]];
function validateDiagramSource(family,bytes,label,legacy=false){
  for(const [edition,path] of schemas){
    if(!path)continue;
    const schema=join(path,family==='Strict'?'schema1':'schema4','dml-diagram.xsd');
    const result=spawnSync('xmllint',['--nonet','--noout','--schema',schema,'-'],{input:bytes,encoding:'utf8'});
    const expected=!(legacy&&edition==='2026-XSD');
    if(expected)assert.equal(result.status,0,result.stderr);
    else{
      assert.notEqual(result.status,0);
      assert.match(result.stderr,/No matching global declaration/u);
    }
    report.schemas.push({family,edition,label,sha256:hash(bytes),schemaSha256:hash(readFileSync(schema)),valid:result.status===0});
  }
}
const headers=[
  ['colorsDefHdr','colors','ColorTransformHeader'],
  ['layoutDefHdr','layout','DiagramDefinitionHeader'],
  ['styleDefHdr','quickStyle','StyleDefinitionHeader'],
];
function header(root,family){
  const uri=family==='Strict'?'http://purl.oclc.org/ooxml/drawingml/diagram':dgm;
  const content=`<${root.replace(/Lst$/u,'')} uniqueId="template"><title val="A"/><desc val="Catalog"/></${root.replace(/Lst$/u,'')}>`;
  return xml(root.endsWith('Lst')?`<${root} xmlns="${uri}">${content}</${root}>`:content.replace(' uniqueId=',` xmlns="${uri}" uniqueId=`));
}
for(const family of ['Transitional','Strict'])test('S-46 '+family+' old header roots and 2026 schema differences',{
  skip:schemas.some(([,path])=>!path)&&'Provide both public XSD roots',
},()=>{
  for(const [name] of headers)for(const tail of ['','Lst'])validateDiagramSource(family,header(name+tail,family),name+tail,true);
  for(const [edition,path] of schemas){
    const schema=readFileSync(join(path,family==='Strict'?'schema1':'schema4','dml-diagram.xsd'),'utf8');
    const newer=edition==='2026-XSD';
    for(const [,,type] of headers)for(const tail of ['','Lst'])
      assert.equal(schema.includes('complexType name="CT_'+type+tail+'"'),!newer);
    for(const name of ['coherent3DOff','phldr'])
      assert.equal(schema.match(new RegExp('<xsd:attribute name="'+name+'"[^>]+>','u'))[0].includes('default="false"'),newer);
    for(const name of ['CT_CTCategories','CT_SDCategories']){
      const category=schema.split('complexType name="'+name+'"')[1].split('</xsd:complexType>')[0];
      assert.ok(category.includes(newer?'<xsd:sequence>':'<xsd:sequence minOccurs="0" maxOccurs="unbounded">'));
      assert.match(category,/<xsd:element name="cat"[^>]+minOccurs="0" maxOccurs="unbounded"/u);
    }
  }
});
for(const [name,part] of headers)for(const tail of ['','Lst'])test('S-46 preserves '+name+tail+' but blocks substitution during migration',t=>{
  const pkg=network(),path='xl/network/'+part+'1.xml';
  pkg[path]=header(name+tail,'Transitional');
  const b=start(t,pkg);
  checkEdit(b,doc=>{
    assert.equal(object(doc).resourceDiagnostic?.code,'XLSX_DIAGRAM_REFERENCE');
    assert.equal(object(doc).diagram,undefined);
  },key=>key===path||key===relations);
  const before=hash(b.serialize());
  assert.throws(()=>b.apply({kind:'document.setConformance',conformance:'strict'}),e=>
    e.code==='XLSX_CONFORMANCE_UNSUPPORTED'&&e.issues.some(i=>i.detail.includes(path)&&i.detail.includes(name+tail)));
  assert.equal(hash(b.serialize()),before);
});
test('S-46 keeps explicit false, true and absent flags distinct',t=>{
  const pkg=network();
  change(pkg,dataPart(1),'phldr="1"','phldr="0" coherent3DOff="1"');
  const nodes=object(start(t,pkg)).diagram.nodes;
  assert.equal(nodes[0].placeholder,false);
  assert.equal(nodes[0].coherent3DOff,true);
  assert.ok(nodes.some(n=>n.coherent3DOff===undefined));
});

for(const damaged of [false,true])test('S-52 '+(damaged?'selects':'retains')+' image fallback separately from ChartEx',t=>{
  const pkg=extended();
  const pic='<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="7" name="Fallback"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="backupImage"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>';
  append(pkg,relations,'Relationships',rel('backupImage',r+'/image','../media/image1.png'));
  change(pkg,drawing,/<mc:Fallback>.*?<\/mc:Fallback>/u,'<mc:Fallback>'+pic+'</mc:Fallback>');
  if(damaged)change(pkg,chartPart,'dataId val="1"','dataId val="3"');
  checkEdit(start(t,pkg),doc=>{
    const d=object(doc);
    assert.equal(d.kind,damaged?'image':'chart');
    assert.equal(d.compatibility.selected,damaged?'fallback':'choice');
    assert.deepEqual(d.compatibility.fallback,{kind:'image',relationshipId:'backupImage',partPath:'xl/media/image1.png'});
    if(damaged)assert.equal(d.resourcePartPath,'xl/media/image1.png');
    else assert.equal(d.chart.format,'chartex');
  },key=>key===relations||key===chartPart||key==='xl/media/image1.png');
});
test('S-52 valid derived series without explicit data binding',t=>{
  const pkg=extended();
  change(pkg,chartPart,'layoutId="paretoLine"><cx:dataId val="2"/>','layoutId="paretoLine" ownerIdx="0">');
  const d=object(start(t,pkg));
  assert.equal(d.compatibility.selected,'choice');
  assert.equal(d.chart.plots[1].series[0].ownerIndex,0);
  assert.equal(d.chart.plots[1].series[0].dataId,undefined);
});
test('S-52 cannot change an unknown extension branch by adding a third style',t=>{
  const pkg=unzipSync(native);
  change(pkg,'xl/charts/chart1.xml','<c:style val="12"/>',
    `<mc:AlternateContent xmlns:mc="${mc}"><mc:Choice xmlns:p="urn:future" Requires="p"><p:style val="119"/></mc:Choice><mc:Fallback><c:style val="12"/></mc:Fallback></mc:AlternateContent>`);
  const b=start(t,pkg),d=object(b,0);
  assert.equal(d.chart.builtInStyle,12);
  assert.equal(d.chart.styleChoice.selected,'fallback');
  const before=hash(b.serialize());
  assert.throws(()=>b.apply({kind:'sheet.setChartElements',sheetId:sheet,drawingId:d.id,builtInStyle:38}),/扩展样式/u);
  assert.equal(hash(b.serialize()),before);
});

test('S-52 foreign elements with a data local name cannot shadow a ChartEx binding',t=>{
  const pkg=extended();
  change(pkg,chartPart,'</cx:chartData>','<future:data xmlns:future="urn:other" id="1"/></cx:chartData>');
  const d=object(start(t,pkg));
  assert.deepEqual(d.chart.plots[0].series[0].values,[12,28,36,24]);
});
for(const variant of ['matching','different plot','unknown wrapper','wrong URI','wrong namespace'])test('S-52 c15 hidden bar series with '+variant,t=>{
  const pkg=unzipSync(native),part='xl/charts/chart1.xml';
  const source=text(pkg[part]).match(/<c:ser>.*?<\/c:ser>/su)[0]
    .replace('<c:ser>','<v:ser>').replace('</c:ser>','</v:ser>')
    .replace('<c:idx val="0"/>','<c:idx val="7"/>').replace('<c:order val="0"/>','<c:order val="7"/>');
  const wrapper=variant==='different plot'?'filteredLineSeries':variant==='unknown wrapper'?'filteredFutureSeries':'filteredBarSeries';
  const uri=variant==='wrong URI'?'urn:other':'{02D57815-91ED-43cb-92C2-25804820EDAC}';
  const namespace=variant==='wrong namespace'?'urn:foreign':'http://schemas.microsoft.com/office/drawing/2012/chart';
  change(pkg,part,'</c:barChart>',`<c:extLst><c:ext uri="${uri}"><v:${wrapper} xmlns:v="${namespace}">${source}</v:${wrapper}></c:ext></c:extLst></c:barChart>`);
  checkEdit(start(t,pkg),doc=>{
    const c=object(doc,0).chart;
    assert.equal(c.plots[0].series.length,variant==='matching'?2:1);
    assert.deepEqual(c.hiddenSeries??[],variant==='matching'?[7]:[]);
  },path=>path===part||path===styleLinks);
});

test('Source and schema manifest accounts for every tested diagram component',()=>{
  assert.equal(new Set(report.sources.map(s=>s.sha256)).size,3);
  for(const [edition,path] of schemas)if(path){
    const checks=report.schemas.filter(r=>r.edition===edition);
    assert.equal(checks.filter(r=>r.label.startsWith('xl/network/')&&r.valid).length,16);
    if(schemas.every(([,p])=>p))assert.equal(checks.filter(r=>r.label.includes('Hdr')).length,12);
  }
  if(process.env.MOKREW_DRAWING_REPORT)writeFileSync(process.env.MOKREW_DRAWING_REPORT,JSON.stringify(report,null,2)+'\n');
});
