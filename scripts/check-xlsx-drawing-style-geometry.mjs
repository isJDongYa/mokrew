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
// Exercise the same source tree through AST, Agent, preview and both XLSX compilers.
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { resolve } from 'node:path';
import { createHash } from 'node:crypto';
import { spawnSync } from 'node:child_process';
import { tmpdir } from 'node:os';
import { after, test } from 'node:test';
import { pathToFileURL } from 'node:url';
import { unzipSync, zipSync, strToU8, strFromU8 } from 'fflate';

const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree', 'node_modules/@mokrew');
const {createXlsxDocumentSession:open} = await import(pathToFileURL(resolve(tree,'growth.document.xlsx/dist/engine/xlsxRuntime/session.js')));
const {parseOoxmlXml,childOoxmlElements:children} = await import(pathToFileURL(resolve(tree,'document/dist/opc/ooxml/xmlAst.js')));
function normalized(n) {
  const attrs = n.attributes.map(a=>[a.name.namespaceUri,a.name.localName,a.value]).sort();
  return [n.name.namespaceUri,n.name.localName,attrs,n.children.map(x=>x.kind==='element'?normalized(x):x.value).filter(x=>typeof x!=='string'||x.trim())];
}
const canonical = (files,path) => normalized(children(parseOoxmlXml(strFromU8(files[path]),path))[0]);
const fx = process.argv[2] ?? process.env.MOKREW_XLSX_FIXTURES;
const port = 'workbook:sheet:2';
const agent = s => s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'object',sheetId:port,query:first(s).id}}).xlsx;
const preview = s => s.ast().preview.workbook.sheets[1].drawings[0];
const input=fs.readFileSync(fx+'/xlsx-106-native-worksheet-shapes-and-text.xlsx');
const draw='xl/drawings/original-station.xml',theme='xl/theme/theme1.xml';
const examples=unzipSync(input);
const initial=strFromU8(examples[draw]);
const namespace='http://schemas.openxmlformats.org/drawingml/2006';
const props=(id,style,extra='',body='<a:bodyPr/>')=>'<d:sp><d:nvSpPr><d:cNvPr id="'+id+'" name="Test '+id+'"/><d:cNvSpPr txBox="1"/></d:nvSpPr><d:spPr>'+extra+'<a:prstGeom prst="upArrow"><a:avLst><a:gd name="adj1" fmla="val 75000"/></a:avLst></a:prstGeom>'+style+'</d:spPr>'+refs+'<d:txBody>'+body+'<a:lstStyle/><a:p><a:r><a:t>line one</a:t></a:r><a:br/><a:r><a:rPr><a:latin typeface="+mn-lt"/></a:rPr><a:t>line two</a:t></a:r></a:p></d:txBody></d:sp>';
const refs='<d:style><a:lnRef idx="2"><a:srgbClr val="BE1234"/></a:lnRef><a:fillRef idx="1"><a:schemeClr val="accent1"><a:alpha val="70000"/><a:alphaMod val="50000"/></a:schemeClr></a:fillRef><a:effectRef idx="3"><a:schemeClr val="accent2"/></a:effectRef><a:fontRef idx="major"><a:schemeClr val="dk1"/></a:fontRef></d:style>';
const first=s=>s.ast().worksheets.get(port).drawings[0];
const xfrm='<a:xfrm rot="5400000" flipH="1"><a:off x="95250" y="190500"/><a:ext cx="1905000" cy="952500"/><a:chOff x="47625" y="95250"/><a:chExt cx="952500" cy="476250"/></a:xfrm>';
const leaf='<a:sp><a:nvSpPr><a:cNvPr id="33" name="Leaf"/><a:cNvSpPr/></a:nvSpPr><a:spPr><a:xfrm><a:off x="142875" y="190500"/><a:ext cx="381000" cy="190500"/></a:xfrm><a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom></a:spPr></a:sp>';
const group='<a:nvGrpSpPr><a:cNvPr id="30" name="Canvas"/><a:cNvGrpSpPr/></a:nvGrpSpPr><a:grpSpPr>'+xfrm+'</a:grpSpPr>'+leaf;
const ns=namespace+'/lockedCanvas';
const lc='<d:graphicFrame><d:nvGraphicFramePr><d:cNvPr id="23" name="Top"/><d:cNvGraphicFramePr/></d:nvGraphicFramePr><d:xfrm><a:off x="0" y="0"/><a:ext cx="1000000" cy="1000000"/></d:xfrm><a:graphic><a:graphicData uri="'+ns+'"><lc:lockedCanvas xmlns:lc="'+ns+'">'+group+'</lc:lockedCanvas></a:graphicData></a:graphic></d:graphicFrame>';
const grp='<d:grpSp>'+group.replaceAll(/<(\/?)a:(nvGrpSpPr|cNvPr|cNvGrpSpPr|grpSpPr|sp|nvSpPr|cNvSpPr|spPr)(?=[ >\/])/gu,'<$1d:$2')+'</d:grpSp>';

const change = (s,kind,parameters) => s.apply({kind:'sheet.'+kind,sheetId:port,drawingId:first(s).id,...parameters});
const bodyPr = values => '<a:bodyPr '+Object.entries(values).map(([k,v])=>k+'="'+v+'"').join(' ')+'/>';
const grad = '<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="ABCDEF"/></a:gs>'+
  '<a:gs pos="100000"><a:schemeClr val="accent1"/></a:gs></a:gsLst><a:lin/></a:gradFill>'+
  '<a:ln><a:headEnd type="triangle"/><a:tailEnd type="triangle"/></a:ln><a:effectLst/>';
const seed = (xml,files=examples,mutate=x=>x) => {
  const content = mutate(initial.replace(/<d:sp>[\s\S]*?<\/d:sp>/u,xml));
  return {...files,[draw]:strToU8(content)};
};
const emit = files => open('style-test.xlsx',zipSync(files));
const create = (xml=props('4','')) => emit(seed(xml));
const styles = s => first(s).tree.appearance;
const modes = ['incremental','full'];

let number = 0;
async function round(s,family,verify,stable) {
  const index = ++number;
  const check = async doc => {
    verify(doc);
    const report = await doc.validateSchema({});
    assert.equal(report.family,family);
    assert.equal(report.issueCount,0,JSON.stringify(report.issues));
  };
  await check(s);
  for (const mode of modes) {
    const {bytes} = s.compile({mode});
    const doc = open('saved-'+mode+'.xlsx',bytes);
    try {
      await check(doc);
      const parts = unzipSync(bytes);
      recordParts(parts,family,mode,index);
      if (stable) {
        for (const path of [draw,theme]) {
          if (mode==='incremental') assert.deepEqual(parts[path],stable[path],mode+' '+path);
          assert.deepEqual(canonical(parts,path),canonical(stable,path),mode+' '+path);
        }
      }
    } finally {doc.close()}
  }
}

for (const family of ['strict','transitional']) {
  const strict = family==='strict';
  const openFor = (t,s=create()) => {
    t.after(()=>s.close());
    if (strict) s.apply({kind:'document.setConformance',conformance:family});
    return s;
  };
  test('S-47 '+family+' theme matrix, phClr, alpha order, font inheritance and direct overrides',async t=>{
    const s = openFor(t);
    const verify = doc => {
      const node = first(doc).tree, style = node.appearance;
      assert.equal(style.themePart,theme);
      assert.deepEqual(style.missing,[]);
      assert.deepEqual([node.fill,node.stroke,node.lineWidth,node.opacity],['#156082','#BE1234',2,35000]);
      assert.deepEqual([style.fill.source,style.fill.color.value,style.line.source],['theme','phClr','theme']);
      assert.deepEqual(style.effects,[{kind:'outerShdw',amount:2,color:'#000000',opacity:63000,angle:90,blur:6}]);
      assert.equal(node.text,'line one\nline two');
      const [major,br,minor] = node.paragraphs[0].runs;
      assert.deepEqual([major.fontFamily,major.noProof,br.text,minor.fontFamily],['Calibri Light',false,'\n','Calibri']);
      assert.equal(preview(doc).tree.fill,node.fill);
      assert.equal(agent(doc).shape.appearance.fill.color.opacity,35000);
      assert.deepEqual(agent(doc).shape.adjustments,[{name:'adj1',formula:'val 75000'}]);
    };
    await round(s,family,verify);
    const invert = props('4','').replace(/(<a:alpha [^>]*>)(<a:alphaMod [^>]*>)/u,'$2$1');
    assert.equal(first(openFor(t,create(invert))).tree.opacity,70000);
    const bg = openFor(t,create(props('4','').replace('fillRef idx="1"','fillRef idx="1002"')));
    assert.deepEqual(styles(bg).fill.color.transforms,[{kind:'tint',value:95000},{kind:'satMod',value:170000}]);
    const gradient = openFor(t,create(props('4','').replace('fillRef idx="1"','fillRef idx="2"')));
    assert.deepEqual(styles(gradient).fill.stops.map(v=>v.position),[0,50000,100000]);
    s.apply({kind:'workbook.setThemeColors',colors:{accent1:'#123456'}});
    assert.equal(first(s).tree.fill,'#123456');
    s.undo();verify(s);
    s.redo();
    change(s,'setDrawingAppearance',{appearance:{fill:'#AF1265'}});
    await round(s,family,doc=>{
      const a = styles(doc);
      assert.deepEqual([a.fill.source,a.fill.color.rgb,a.line.color.rgb],['local','#AF1265','#BE1234']);
      assert.equal(a.references.fill.color.rgb,'#123456');
    });
  });

  test('S-47 '+family+' omitted vs explicit defaults, gradient, line ends, columns, wrapping and vertical text',async t=>{
    const s = openFor(t,create(props('4',grad)));
    const defaults = first(s).tree.body;
    // The older schema already supplied upright. Edition 5 adds 18 or 16 defaults.
    assert.equal(defaults.upright,false);
    assert.equal(Object.keys(defaults).length,1+(strict?18:16));
    assert.equal(defaults.rot,strict?0:undefined);
    assert.equal(defaults.spcFirstLastPara,strict?false:undefined);
    const full = grad.replace('<a:lin/>','<a:lin ang="0" scaled="1"/>').replace('<a:ln>','<a:ln algn="ctr">')
      .replaceAll('type="triangle"','type="triangle" w="med" len="med"');
    const explicit = openFor(t,create(props('4',full,'',bodyPr(defaults)).replace('<a:rPr>','<a:rPr noProof="0">')));
    const verify = doc => {
      const a = styles(doc);
      assert.deepEqual(a,styles(explicit));
      assert.deepEqual([a.fill.angle,a.fill.scaled,a.fill.source,a.line.alignment],[0,true,'local','ctr']);
      assert.deepEqual(a.fill.stops.map(v=>v.color.rgb),['#ABCDEF','#156082']);
      for (const end of [a.line.head,a.line.tail]) assert.deepEqual(end,{type:'triangle',width:'med',length:'med'});
      assert.deepEqual(a.effects,[]);
      assert.deepEqual(first(doc).tree.body,defaults);
      assert.deepEqual(first(doc).tree.paragraphs,first(explicit).tree.paragraphs);
    };
    await round(s,family,verify);
    await round(explicit,family,verify);
    const custom = {...defaults,wrap:'none',vert:'eaVert',numCol:2,spcCol:9525,lIns:19050,tIns:28575,rIns:38100,bIns:47625};
    const path = props('4',grad.replace('<a:lin/>','<a:path/>'),'',bodyPr(custom));
    const columns = openFor(t,create(path));
    const explicitPath = openFor(t,create(path.replace('<a:path/>','<a:path path="shape"/>')));
    await round(columns,family,doc=>{
      assert.equal(styles(doc).fill.path,'shape');
      assert.deepEqual(styles(doc).fill,styles(explicitPath).fill);
      assert.deepEqual(first(doc).tree.body,custom);
      assert.equal(agent(doc).shape.body.numCol,2);
    });
  });

  test('S-47 '+family+' retained body rotation and paragraph spacing survive unrelated edits',t=>{
    const s=openFor(t,create(props('4','','',bodyPr({rot:2700000,spcFirstLastPara:true}))));
    const verify=doc=>{
      const shape=first(doc).tree.body,seen=agent(doc).shape.body;
      for(const source of [shape,seen]){
        assert.equal(source.rot,2700000);
        assert.equal(source.spcFirstLastPara,true);
      }
    };
    verify(s);
    const original=unzipSync(s.serialize());
    s.apply({kind:'sheet.setCell',sheet:port,cell:'Z99',value:47});
    verify(s);assert.ok(s.undo());verify(s);assert.ok(s.redo());verify(s);
    for(const mode of modes){
      const {bytes}=s.compile({mode}),parts=unzipSync(bytes);
      assert.deepEqual(canonical(parts,draw),canonical(original,draw));
      const copy=open('retained-body.xlsx',bytes);
      try{verify(copy)}finally{copy.close()}
      const roots=[process.env.MOKREW_XLSX_SCHEMA_ROOT,process.env.MOKREW_XLSX_2026_SCHEMA_ROOT];
      if(!roots.some(Boolean))continue;
      for(const [index,root] of roots.entries()){
        const path=resolve(root,strict?'schema1':'schema4','dml-spreadsheetDrawing.xsd');
        const run=spawnSync('xmllint',['--nonet','--noout','--schema',path,'-'],{input:parts[draw]});
        const diagnostics=run.stderr.toString();
        if(strict||!index)assert.equal(run.status,0,diagnostics);
        else {
          assert.equal(run.status,3,diagnostics);
          const rejected=[...diagnostics.matchAll(/attribute '([^']+)': The attribute/uig)].map(m=>m[1]);
          assert.deepEqual(rejected.sort(),['rot','spcFirstLastPara']);
        }
      }
    }
  });
  test('S-47 '+family+' HSL hue in 60000ths of a degree and linear scRGB channels',async t=>{
    const shape = props('4','<a:solidFill><a:hslClr hue="7200000" sat="100%" lum="50%"/></a:solidFill>'+
      '<a:ln><a:solidFill><a:scrgbClr r="100%" g="0%" b="0%"/></a:solidFill></a:ln>');
    const s = openFor(t,create(shape));
    await round(s,family,doc=>{
      const a = styles(doc);
      assert.deepEqual([a.fill.color.rgb,a.line.color.rgb,a.missing],['#00FF00','#FF0000',[]]);
    });
  });

  test('S-47 '+family+' missing theme and missing typeface remain distinguishable',async t=>{
    const files = seed(props('4',''));
    delete files[theme];
    for (const path of ['xl/_rels/workbook.xml.rels','[Content_Types].xml']) {
      files[path] = strToU8(strFromU8(files[path]).replace(/<[^<>]*theme1\.xml[^<>]*>/gu,''));
    }
    const noTheme = openFor(t,emit(files));
    const noFont = openFor(t,emit(seed(props('4',''),{...examples,
      [theme]:strToU8(strFromU8(examples[theme]).replace('<a:latin typeface="Calibri Light"','<a:latin typeface=""'))})));
    await round(noTheme,family,doc=>assert.deepEqual(styles(doc).missing,['theme']));
    await round(noFont,family,doc=>{
      assert.deepEqual(styles(doc).missing,['font']);
      assert.equal(first(doc).tree.fill,'#156082');
      assert.equal(first(doc).tree.paragraphs[0].runs[2].fontFamily,'Calibri');
    });
  });

  test('S-48 '+family+' grouping, child coordinate origin, scale, flip then rotation, locked canvas',async t=>{
    for (const locked of [false,true]) {
      const files = seed(locked?lc:grp);
      const s = openFor(t,emit(files));
      const verify = doc => {
        const f = first(doc), child = f.tree.children[0];
        assert.deepEqual([f.kind,!!f.lockedCanvas,f.numericId,child.id],['group',locked,locked?23:30,'33']);
        assert.equal(!!agent(doc).lockedCanvas,locked);
        assert.equal(!!preview(doc).lockedCanvas,locked);
        assert.deepEqual(child.transform.emu.x,142875);
        const expected = [0,-2,-2,0,140,150];
        child.matrix.forEach((v,i)=>assert.ok(Math.abs(v-expected[i])<1e-9));
      };
      if (locked) {
        const before = s.historyInfo();
        assert.throws(()=>change(s,'setDrawingAnchor',{anchor:{kind:'absolute',x:10,y:30,width:240,height:50}}),/锁定画布/u);
        assert.throws(()=>change(s,'deleteDrawing',{}),/锁定画布/u);
        assert.deepEqual(s.historyInfo(),before);
      }
      s.apply({kind:'sheet.setCell',sheet:'workbook:sheet:1',cell:'Z200',value:'independent'});
      await round(s,family,verify,strict?undefined:files);
    }
  });

  test('S-48 '+family+' single, absolute, two-cell anchors, original EMUs and editAs',async t=>{
    const s = openFor(t);
    assert.equal(first(s).anchorSource.editAs,'oneCell');
    assert.deepEqual(first(s).anchorSource.from,{row:4,column:2,rowOffsetEmu:0,columnOffsetEmu:0});
    change(s,'setDrawingAnchor',{anchor:{kind:'absolute',x:10,y:30,width:240,height:50}});
    await round(s,family,doc=>{
      const src = first(doc).anchorSource;
      assert.deepEqual([src.editAs,src.xEmu,src.yEmu,src.widthEmu,src.heightEmu],['absolute',95250,285750,2286000,476250]);
    });
    const anchor = {kind:'twoCell',from:{row:4,column:3,rowOffset:1,columnOffset:2},to:{row:8,column:6,rowOffset:3,columnOffset:4}};
    change(s,'setDrawingAnchor',{anchor});
    await round(s,family,doc=>{
      assert.deepEqual(first(doc).anchor,anchor);
      assert.equal(first(doc).anchorSource.editAs,'twoCell');
      assert.deepEqual(agent(doc).anchorSource.to,{row:7,column:5,rowOffsetEmu:28575,columnOffsetEmu:38100});
    });
    for (const editAs of ['oneCell','absolute']) {
      const original = seed(props('4',''),examples,xml=>xml
        .replace('<d:oneCellAnchor>','<d:twoCellAnchor editAs="'+editAs+'">')
        .replace('<d:ext cx="1714500" cy="628650"/>','<d:to><d:col>5</d:col><d:colOff>11234</d:colOff><d:row>8</d:row><d:rowOff>36789</d:rowOff></d:to>')
        .replace('</d:oneCellAnchor>','</d:twoCellAnchor>'));
      const mixed = openFor(t,emit(original));
      mixed.apply({kind:'sheet.setCell',sheet:port,cell:'Z200',value:'test'});
      await round(mixed,family,doc=>{
        const src = first(doc).anchorSource;
        assert.deepEqual([src.editAs,src.moveWithCells,src.resizeWithCells],[editAs,editAs==='oneCell',false]);
        assert.deepEqual(src.to,{row:8,column:5,rowOffsetEmu:36789,columnOffsetEmu:11234});
      },strict?undefined:original);
    }
  });
}

// Validate the output, not the template. Register lockedCanvas for the older strict wildcard.
// A single schema set is shared by all outputs of the same conformance and edition.
const samples = [];
const sha256 = bytes => createHash('sha256').update(bytes).digest('hex');
function recordParts(parts,family,mode,index) {
  for (const path of [draw,theme]) {
    const bytes = parts[path];
    if (bytes) samples.push({family,mode,index,path,bytes,sha256:sha256(bytes)});
  }
}
after(()=>{
  const roots = [process.env.MOKREW_XLSX_SCHEMA_ROOT,process.env.MOKREW_XLSX_2026_SCHEMA_ROOT];
  if (!roots.some(Boolean)) return;
  assert.ok(roots.every(Boolean),'Provide both old and new local schema roots.');
  const temp = fs.mkdtempSync(resolve(tmpdir(),'drawing-schema-'));
  const results = [];
  try {
    for (const [index,root] of roots.entries()) {
      const edition = ['ECMA','ISO2026-XSD'][index];
      for (const family of ['strict','transitional']) {
        const dir = resolve(root,family==='strict'?'schema1':'schema4');
        const meta = {};
        const imports = ['spreadsheetDrawing','lockedCanvas','main'].map(type=>{
          const path = resolve(dir,'dml-'+type+'.xsd');
          const schema = fs.readFileSync(path);
          const target = strFromU8(schema).match(/targetNamespace="([^"]+)"/u)[1];
          meta[type] = sha256(schema);
          return '<xs:import namespace="'+target+'" schemaLocation="'+pathToFileURL(path).href+'"/>';
        });
        const schema = resolve(temp,'suite.xsd');
        fs.writeFileSync(schema,'<xs:schema xmlns:xs="http://www.w3.org/2001/XMLSchema">'+imports.join('')+'</xs:schema>');
        const docs = samples.filter(sample=>sample.family===family);
        const files = docs.map(({bytes},number)=>{
          const dest = resolve(temp,number+'.xml');
          fs.writeFileSync(dest,bytes);
          return dest;
        });
        const result = spawnSync('xmllint',['--nonet','--noout','--schema',schema,...files],{encoding:'utf8'});
        const errors = result.stderr.split('\n').filter(line=>!line.endsWith(' validates')).join('\n');
        assert.equal(result.status,0,[edition,family,errors].join(' '));
        assert.equal(result.stderr.split(' validates').length-1,files.length);
        results.push({edition,family,schemas:meta,checked:files.length});
      }
    }
    const report = {fixture:sha256(input),results,parts:samples.map(({bytes,...record})=>record)};
    if (process.env.MOKREW_DRAWING_REPORT) fs.writeFileSync(process.env.MOKREW_DRAWING_REPORT,JSON.stringify(report,null,2)+'\n');
    console.log('external schemas',JSON.stringify(results.map(({edition,family,checked})=>({edition,family,checked}))));
  } finally {fs.rmSync(temp,{recursive:true,force:true})}
});
