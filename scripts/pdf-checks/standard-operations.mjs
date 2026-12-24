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
import {installed} from '../document-check.mjs';
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {execFileSync} from 'node:child_process';
import {readFileSync, writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {canvas} from './support/raster.mjs';
const { createCanvas,loadImage } = canvas;
import {sample, engine, sha, out, save, parse, compile} from './support/runtime.mjs';

const {createPdfPreviewDocumentSourceFromAst:preview,readPdfDocumentBuffer:reopen}=await engine('pdfEngine');
const {readPdfAstContentStream:content,applyPdfDocumentAstMutation:apply}=await engine('document/pdfDocumentAst');
const {parsePdfContentStreamAst:program,validatePdfContentStreamAst:validate}=await engine('content/pdfContentStream');
const {replacePdfContentStreamAstNodes:replace}=await engine('document/pdfDocumentContentAst');
const {createPdfIncrementalUpdate:fixture}=await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');

const {renderPdfPageToCanvas}=await installed('document/dist/canvas/pdfCanvasDevice.js');
const ref=(objectNumber,generationNumber=0)=>({kind:'ref',objectNumber,generationNumber});
const dict=entries=>({kind:'dict',entries});
const name=value=>({kind:'name',value});
const original='pdf-36-lexical-objects-and-extensions.pdf';
const source=sample(original),stream=ref(4),resources=ref(7,3);
const strict=b=>{
  const a=parse(b,{strictFields:true,strictSyntax:true,strictPageTree:true,repairPageTree:false});
  assert.deepEqual(a.pageTreeRepairs,[]);
  assert.deepEqual(a.source.crossReferenceRepairs,[]);
  return a;
};
const initial=strict(source);
const props=dict({ExtGState:dict({Half:dict({Type:name('ExtGState'),ca:.5,CA:1})}),
  Properties:dict({Description:dict({MCID:4,ActualText:'Alt'})}),...initial.model.resolve(resources).entries});
const targets=Object.fromEntries([
  ...'q Q cm w J j M d i ri gs m l c v y h re S s f F f* B B* b b* n W W* BT ET Tc Tw Tz TL Tf Tr Ts Td TD Tm T* Tj TJ'.split(' '),"'",
  '"', 'd0','d1','CS','cs','SC','SCN','sc','scn','G','g','RG','rg','K','k','sh','BI','ID','EI','Do','MP','DP','BMC','BDC','EMC','BX','EX'
].map((op,i)=>[op,'S07-'+String(i+1).padStart(3,'0')]));
const paste=(a,commands,objects=[])=>{
  const ast=replace(content(a,stream),program(Buffer.from(commands,'latin1')).nodes);
  assert.deepEqual(validate(ast),[]);
  return apply(a,{contentStreams:[{ref:stream,ast}],objects});
};
const store=(tag,bytes)=>{
  const file=join(out,tag+'.pdf');
  writeFileSync(file,bytes);
  return readFileSync(file);
};
async function raster(page,tag,document) {
  const sharedImageCache=new Map();
  for(const {resourceId} of page.images) {
    const file=await document.readImageResourceBuffer(resourceId);
    sharedImageCache.set(resourceId,loadImage(file.buffer));
  }
  const canvas=createCanvas(page.width,page.height);
  await renderPdfPageToCanvas({canvas,page,scale:1,renderResources:page.renderResources,sharedImageCache,
    browserRuntime:{document:{createElement:()=>createCanvas(1,1)}}});
  // The desktop composites its transparent page canvas over the paper.
  const ctx=canvas.getContext('2d');
  ctx.save();
  ctx.resetTransform();
  ctx.globalCompositeOperation='destination-over';
  ctx.fillStyle='white';
  ctx.globalAlpha=1;
  ctx.fillRect(0,0,page.width,page.height);
  ctx.restore();
  const pixels=ctx.getImageData(0,0,page.width,page.height).data;
  if (tag) writeFileSync(join(out,tag+'.png'),canvas.toBuffer('image/png'));
  return pixels;
}
async function independent(tag) {
  const base=join(out,tag);
  execFileSync(process.env.MOKREW_TEST_PDFTOPPM??'pdftoppm',['-r','72','-png','-singlefile',base+'.pdf',base+'-reference']);
  const im=await loadImage(base+'-reference.png');
  assert.deepEqual([im.width,im.height],[500,280]);
  const canvas=createCanvas(500,280),ctx=canvas.getContext('2d');
  ctx.drawImage(im,0,0);
  return ctx.getImageData(0,0,500,280).data;
}
const white=[255,255,255],black=[0,0,0],red=[255,0,0],pink=[255,127,127],blue=[0,0,255];
const rgb=(data,x,y)=>Array.from(data.slice((500*(279-y)+x)*4,(500*(279-y)+x)*4+3));
function wrongOperands(a,op,tag) {
  const originalStream=a.model.resolve(stream);
  const ast=content(a,stream);
  const node=ast.nodes.find(n=>n.operator===op);
  const commands=originalStream.data.toString('latin1');
  const start=node.sourceSpan.start;
  const changed=Buffer.from(commands.slice(0,start)+'123 '+commands.slice(start),'latin1');
  const raw=fixture(a.model,{objects:[{ref:stream,value:{...originalStream,data:changed}}]});
  const parsed=strict(store(tag,raw));
  const issue=validate(content(parsed,stream)).find(d=>d.operator===op);
  assert.equal(issue?.code,'pdf-content.operand-count',op+' invalid operand count');
  return {sha256:sha(raw),issue};
}
async function run(tag,ops,make,verify,objects=[],negative=wrongOperands) {
  const material=paste(initial,make(0),[{ref:resources,value:props},...objects]);
  const start=store(tag+'-input',compile(material));
  const before=strict(start);
  const baseline=await reopen(tag+'.pdf',start);
  assert.deepEqual(baseline.pages[0].diagnostics,[]);
  const draft=paste(before,make(1));
  assert.ok(draft.revision>before.revision);
  const activeSource=preview(tag+'.pdf',draft);
  const live=await activeSource.createPreviewSnapshot(path=>path);
  const current={...live.pages[0],renderResources:live.renderResources};
  const saved=store(tag+'-saved',compile(draft));
  assert.ok(!saved.equals(start) && saved.subarray(0,start.length).equals(start));
  const reopened=strict(saved);
  const after=(await reopen(tag+'.pdf',saved)).pages[0];
  assert.deepEqual(after.diagnostics,[]);
  const tokens=content(reopened,stream).nodes;
  const programOps=after.operations.filter(n=>n.scope.contentReference?.[0]===4 && !n.scope.resources.length);
  assert.deepEqual(tokens.map(n=>n.operator),programOps.map(n=>n.operator));
  const rasterAfter=await raster(after,tag+'-saved',preview(tag+'.pdf',reopened));
  assert.equal(sha(await raster(current,undefined,activeSource)),sha(rasterAfter),'active AST and reopened raster');
  const compare=await independent(tag+'-saved');
  const probes=[];
  const probe=(x,y,expected,tolerance=4,external=expected)=>{
    const own=rgb(rasterAfter,x,y),refPixel=rgb(compare,x,y);
    assert.ok(own.every((v,i)=>Math.abs(v-expected[i])<=tolerance),tag+' native '+[x,y,own,expected]);
    assert.ok(refPixel.every((v,i)=>Math.abs(v-external[i])<=tolerance),tag+' reference '+[x,y,refPixel,external]);
    probes.push({x,y,expected,own,reference:refPixel});
  };
  const checks=(await verify(after,probe,baseline.pages[0],tokens,reopened))??{};
  const summary={original,originalSha256:sha(source),input:sha(start),saved:sha(saved),revision:draft.revision,
    version:reopened.source.effectiveVersion,stream,operations:programOps,renderOps:after.renderOps,
    inputOperators:baseline.pages[0].operations,checks,probes,native:sha(rasterAfter),reference:sha(compare)};
  save(tag,summary);
  for (const operator of ops) {
    const id=targets[operator];
    assert.ok(id,operator);
    const hit=['ID','EI'].includes(operator) ? 'BI' : operator;
    const index=tokens.findIndex(n=>n.operator===hit);
    assert.ok(index>=0,operator);
    const malformed=await negative?.(reopened,operator,tag+'-'+id+'-invalid');
    save(id,{id,tag,operator,index,nodeId:tokens[index].nodeId,span:tokens[index].sourceSpan,
      source:reopened.objectNodes.get('4 0').source,input:summary.input,saved:summary.saved,malformed});
  }
}
test('S07 nested graphics state and non-origin pivot',async()=>{
  await run('stack',['q','Q','cm'],flag=>[
    '0 0 1 RG 4 w q 10 w 10 10 140 80 re W n q 20 w 50 0 40 120 re W n',
    '0 50 m 200 50 l S Q 0 75 m 200 75 l S Q 0 110 m 200 110 l S',
    'q 1 0 0 1 200 30 cm',flag?'0 1 -1 0 40 0 cm':'1 0 0 1 0 0 cm','1 0 0 rg 30 5 40 10 re f Q'
  ].join(' '),(page,probe,base)=>{
    let width=1,clips=0;const stack=[],strokes=[],transforms=[];
    for (const op of page.renderOps) {
      if (op.type==='setLineWidth') width=op.width;
      if (op.type==='save') stack.push([width,clips]);
      if (op.type==='restore') [width,clips]=stack.pop();
      if (op.type==='clip') clips++;
      if (op.type==='stroke') strokes.push({width,clips,depth:stack.length});
      if (op.type==='transform') transforms.push(op.matrix);
    }
    assert.deepEqual(strokes,[{width:20,clips:2,depth:2},{width:10,clips:1,depth:1},{width:4,clips:0,depth:0}]);
    assert.deepEqual([stack.length,width,clips],[0,4,0]);
    assert.deepEqual(transforms,[[1,0,0,1,200,30],[0,1,-1,0,40,0]]);
    assert.notDeepEqual(base.renderOps,page.renderOps);
    for(const [x,y,c] of [[60,57,blue],[30,50,white],[30,72,blue],[160,75,white],[165,110,blue],[165,114,white],
      [230,75,red],[260,40,white]]) probe(x,y,c);
    return {strokes,transforms};
  });
});

test('S07 path vertices, implicit handles and signed rectangle',async()=>{
  await run('vertices',['m','l','c','v','y','h','re'],flag=>
    '0 0 1 RG 4 w 20 30 m 60 30 l 60 80 110 80 110 30 c 150 90 170 30 v '+
    (flag?'180 60':'185 70')+' 230 30 y h 320 30 -60 80 re S',(page,probe,base)=>{
    const curves=page.renderOps.filter(c=>c.type==='curveTo');
    assert.deepEqual(curves.map(c=>[...c.start,c.x1,c.y1,c.x2,c.y2,c.x3,c.y3]),[
      [60,30,60,80,110,80,110,30],[110,30,110,30,150,90,170,30],[170,30,180,60,230,30,230,30]]);
    assert.equal(page.renderOps.find(c=>c.type==='rectangle').width,-60);
    assert.equal(page.renderOps.filter(c=>c.type==='closePath').length,1);
    assert.equal(base.renderOps.filter(c=>c.type==='curveTo')[2].x1,185);
    probe(40,30,blue);probe(85,67,blue);probe(105,30,blue);probe(260,55,blue);probe(280,55,white);
    return {curves};
  });
});

for (const op of ['S','s','f','F','f*','B','B*','b','b*','n']) {
  test('S07 winding, opacity, closure and reset '+op,async()=>{
    const tag='paint-'+targets[op];
    await run(tag,[op],flag=>'/Half gs 1 0 0 rg 0 0 1 RG 6 w '+
      '130 245 m 195 40 l 25 165 l 235 165 l 65 40 l '+(flag?op:op==='n'?'B':'n')+
      ' 0 0 0 RG 4 w 280 80 m 400 80 l S',(page,probe)=>{
      const fill=!['S','s','n'].includes(op);
      const stroke=['S','s','B','B*','b','b*'].includes(op);
      const close=['s','b','b*'].includes(op);
      const rule=op.endsWith('*') ? 'evenodd' : 'nonzero';
      const commands=page.renderOps;
      const end=commands.find(item=>['stroke','fillStroke','fill','endPath'].includes(item.type));
      assert.equal(end.type,stroke ? fill ? 'fillStroke' : 'stroke' : fill ? 'fill' : 'endPath');
      if (fill) assert.equal(end.rule,rule);
      assert.equal(commands.some(item=>item.type==='closePath'),close);
      const alpha=commands.find(item=>item.type==='setGraphicsAlpha');
      assert.deepEqual([alpha.fillAlpha,alpha.strokeAlpha],[.5,1]);
      assert.equal(commands.filter(c=>c.type==='beginPath').length,2);
      probe(130,125,fill && rule==='nonzero' ? pink : white);
      probe(130,205,fill ? pink : white);
      probe(350,80,black);
      probe(310,123,white);
      if (stroke) probe(130,165,blue);
      if (close || op==='S' || op==='n') probe(115,198,close?blue:white);
      return {fill,stroke,close,rule,alpha};
    });
  });
}

for(const op of ['W','W*']) test('S07 intersect pending clip '+op,async()=>{
  await run('clip-'+targets[op],[op],flag=>'q 20 20 180 170 re W n 60 60 220 170 re 85 85 '+
    (flag?'70 70':'30 30')+' re '+op+' n 0 0 1 rg 0 0 500 280 re f Q 1 0 0 rg 300 120 80 80 re f',
    (page,probe)=>{
      const clips=page.renderOps.filter(item=>item.type==='clip');
      assert.deepEqual(clips.map(item=>item.rule),['nonzero',op==='W'?'nonzero':'evenodd']);
      for(const item of clips)assert.equal(page.renderOps[page.renderOps.indexOf(item)+1].type,'endPath');
      probe(30,30,white);probe(65,70,blue);probe(135,135,op==='W'?blue:white);
      probe(240,135,white);probe(175,205,white);probe(320,145,red);
      return {clips};
    });
});
test('S07 device colors stay scoped to filling and stroking',async()=>{
  await run('colors',['G','g','RG','rg','K','k'],flag=>[
    '8 w 0 G 0.5 g 25 55 110 110 re B',
    'q 0 0 1 RG 1 0 0 rg 180 55 110 110 re B',
    'q 1 0 0 0 K',flag?'0 1 0 0 k':'0 0 1 0 k','335 55 110 110 re B Q 180 210 110 35 re B',
    'Q 25 210 110 35 re B q -1 1.5 0 RG 2 g 335 210 110 35 re B Q'
  ].join(' '),(page,probe,base)=>{
    const states=page.renderOps.filter(c=>c.color).map(c=>[c.type,c.color]);
    assert.deepEqual(states.map(x=>x[1]),[[0,0,0],[.5,.5,.5],blue.map(x=>x/255),red.map(x=>x/255),
      [0,1,1],[1,0,1],[0,1,0],[1,1,1]]);
    assert.deepEqual(states.map(x=>x[0]),Array.from({length:4},()=>['setStrokeColor','setFillColor']).flat());
    assert.deepEqual(base.operations.find(o=>o.operator==='k').operands,[0,0,1,0]);
    assert.deepEqual(page.operations.find(o=>o.operator==='k').operands,[0,1,0,0]);
    for(const y of [100,225]){
      probe(25,y,black);probe(70,y,[128,128,128]);probe(180,y,blue);probe(230,y,red);
    }
    // The independent interpreter uses an ICC simulation for device CMYK.
    probe(335,95,[0,255,255],12,[0,173,239]);
    probe(400,95,[255,0,255],12,[236,0,140]);
    probe(335,225,[0,255,0]);probe(370,225,white);
    return {states};
  });
});

test('S07 line shape and signed dash phase on a closed contour',async()=>{
  await run('line',['w','J','j','M','d','i'],flag=>
    'q 0 0 1 RG 8 w 1 J 2 j 1.8 M [20 12] '+(flag?'-8':'8')+' d 4 i 25 36 m 185 36 l 100 150 l h S Q '+
    'q 10 w 0 J 0 j 1 M 230 80 m 245 180 l 260 80 l S 2 J 299 80 m 307 80 l S Q '+
    'q 0 w 0 i 1 j [1 0 4] -12 d [] 0 d 370 190 m 430 210 l S Q',
    (page,probe,base)=>{
      const val=type=>page.renderOps.filter(item=>item.type===type);
      assert.deepEqual(val('setLineWidth').map(c=>c.width),[8,10,0]);
      assert.deepEqual(val('setLineJoin').map(c=>c.style),['bevel','miter','round']);
      assert.deepEqual(val('setLineCap').map(c=>c.style),['round','butt','square']);
      assert.deepEqual(val('setMiterLimit').map(c=>c.limit),[1.8,1]);
      assert.equal(val('setFlatnessTolerance')[0].flatness,4);
      assert.deepEqual(val('setDash').map(c=>c.phase),[56,8,0]);
      assert.deepEqual(page.operations.find(o=>o.operator==='d').operands,[[20,12],-8]);
      assert.equal(base.renderOps.find(item=>item.type==='setDash').phase,8);
      assert.equal(val('closePath').length,1);
      probe(41,36,blue);probe(59,36,white);probe(301,80,black);probe(311,80,black);
      return {dash:val('setDash')};
    });
});

test('S07 invalid graphics parameters are located, skipped, and cannot be introduced by editing',async()=>{
  const bad=['-1 w','3 J','0.5 J','-1 j','0.9 M','[-1 1] 0 d','[0 0 0] 0 d','-1 i','101 i','8 Tr','-1 Tr'];
  const valid='q 10 10 m 300 30 l S Q';
  const raw=fixture(initial.model,{objects:[{ref:stream,value:{...initial.model.resolve(stream),data:Buffer.from(bad.join(' ')+' '+valid)}}]});
  const opened=strict(store('ranges',raw));
  const ast=content(opened,stream);
  const issues=validate(ast);
  assert.equal(issues.length,bad.length);
  for(const [i,record] of issues.entries()){
    assert.equal(record.code,'pdf-content.operand-range');
    assert.equal(opened.model.resolve(stream).data.subarray(record.sourceSpan.start,record.sourceSpan.end).toString(),bad[i]);
  }
  const page=(await reopen('ranges.pdf',raw)).pages[0];
  assert.equal(page.diagnostics.length,bad.length);
  assert.deepEqual(page.renderOps.map(item=>item.type),['save','beginPath','moveTo','lineTo','stroke','restore']);
  assert.ok(compile(opened).equals(raw));
  const results=[];
  for (const src of bad) {
    const next=replace(content(initial,stream),program(src+' '+valid).nodes);
    const draft=apply(initial,{contentStreams:[{ref:stream,ast:next}]});
    assert.throws(()=>compile(draft),{code:'pdf-content.operand-range'});
    results.push({src,refused:true});
  }
  save('ranges',{results,issues,hash:sha(raw)});
});
const fontInput='pdf-40-native-text-clipping-and-type3-atlas.pdf';
const atlas=strict(sample(fontInput));
const streamValue=(data,entries={})=>({kind:'stream',dict:dict(entries),data:Buffer.from(data,'latin1')});
const unicode=[
  '/CIDInit /ProcSet findresource begin 12 dict begin begincmap',
  '/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def',
  '/CMapName /XXGlyphs def /CMapType 2 def',
  '1 begincodespacerange <00> <ff> endcodespacerange',
  '3 beginbfchar <20> <0020> <41> <0041> <42> <00660069> endbfchar',
  'endcmap CMapName currentdict /CMap defineresource pop end end'
].join('\n');
const fontObjects=[
  {ref:resources,value:dict({...props.entries,Font:dict({Face:ref(11)})})},
  {ref:ref(11),value:dict({...atlas.model.resolve(ref(7)).entries,FontDescriptor:ref(12),ToUnicode:ref(14)})},
  {ref:ref(12),value:dict({...atlas.model.resolve(ref(8)).entries,FontFile2:ref(13)})},
  {ref:ref(13),value:atlas.model.resolve(ref(9))},
  {ref:ref(14),value:streamValue(unicode)},
];
const textCommands=flag=>[
  '0 0 1 rg 1 0 0 RG 1 w BT /Face 40 Tf 2 Tc 6 Tw 80 Tz 38 TL 2 Tr 5 Ts',
  '1 0 0 1 35 217 Tm (A B) Tj (A) Tj T* (A) Tj ET',
  '0 0 0 RG 3 w 260 20 m 260 235 l S',
  'BT /Face 30 Tf 0 Tr 0 Tc 0 Tw 100 Tz 0 Ts 0 1 -1 0 295 40 Tm',
  '5 -25 Td [(A)',flag?'-200':'-100','(B) 100 ( A)] TJ 0 -34 TD (A) Tj',
  "(B) ' 6 2 (A B) \" T* (A) Tj ET"
].join(' ');
test('S07 text matrices, word gaps, glyph clusters, TJ signs and line operators',async()=>{
  await run('text',['BT','ET','Tc','Tw','Tz','TL','Tf','Tr','Ts','Td','TD','Tm','T*','Tj','TJ',"'",'"'],
    textCommands,(page,probe,base)=>{
      const sequence=page=>[...page.textItems].sort((a,b)=>a.contentSource.operatorIndex-b.contentSource.operatorIndex
        || a.contentSource.textOperandIndex-b.contentSource.textOperandIndex);
      const items=sequence(page);
      const info=items.map(i=>({text:i.text,transform:i.transform,width:i.width,advances:i.advances,content:i.contentSource}));
      save('text-geometry',{info,render:page.renderOps,operations:page.operations});
      const glyphs=page.renderOps.filter(o=>o.type==='showGlyphRun');
      assert.equal(glyphs[0].renderingMode,2);
      assert.equal(glyphs.at(-1).renderingMode,0);
      const separators=page.renderOps.map(o=>o.type).filter(t=>['beginText','endText','stroke'].includes(t));
      assert.deepEqual(separators,['beginText','endText','stroke','beginText','endText']);
      assert.deepEqual(items.map(i=>i.text),['A fi','A','A','A','fi',' A','A','fi','A fi','A']);
      const expected=[[35,222,57.6],[92.6,222,20.8],[35,184,20.8],[320,45,18],[320,69,18],
        [320,84,27],[354,45,18],[388,45,18],[422,45,57],[456,45,20]];
      for (const [index,[x,y,w]] of expected.entries()) {
        const item=items[index];
        assert.ok(Math.abs(item.x-x)<1e-6 && Math.abs(item.y-y)<1e-6 && Math.abs(item.width-w)<1e-6,JSON.stringify([index,item.x,item.y,item.width]));
        assert.deepEqual(item.transform.slice(0,4),index<3?[1,0,0,1]:[0,1,-1,0]);
        assert.equal(item.fontSize,index<3?40:30);
      }
      assert.equal(items[0].advances.length,3);
      assert.deepEqual(items[0].advances.map(t=>[t[0],Number(t[1].toFixed(2))]),[['A',20.8],[' ',16],['fi',20.8]]);
      assert.equal(items[4].y-sequence(base)[4].y,3);
      assert.deepEqual(page.operations.find(o=>o.operator==='TJ').operands,[['A',-200,'B',100,' A']]);
      probe(260,125,black);
      probe(40,237,blue);
      probe(82,237,blue);
      probe(305,55,blue);
      probe(310,76,blue);
      probe(60,234,white);
      return {fontInput,info,expected};
    },fontObjects);
});
test('S07 inline samples contain space EI space, NUL and line breaks',async()=>{
  const data=Buffer.from([9,32,69,73,32,0,10,210]);
  const commands=flag=>'q 160 0 0 80 50 50 cm BI /W 8 /H 1 /BPC 8 /CS /G ID\n'+
    (flag?data:Buffer.alloc(8,90)).toString('latin1')+'\nEI Q 1 0 0 rg 250 50 100 80 re f';
  await run('inline',['BI','ID','EI'],commands,(page,probe,base,tokens,a)=>{
    const raw=a.model.resolve(stream).data;
    const node=tokens.find(n=>n.operator==='BI');
    const image=node.inlineImage;
    const cut=s=>raw.subarray(s.start,s.end);
    const dict=image.dict.entries;
    assert.deepEqual([dict.Width,dict.Height,dict.ColorSpace.value,dict.BitsPerComponent],[8,1,'DeviceGray',8]);
    assert.deepEqual([...image.data],[...data]);
    assert.equal(cut(image.spans.id).toString(),'ID');
    assert.equal(cut(image.spans.ei).toString(),'EI');
    assert.deepEqual(cut(image.spans.data),data);
    assert.deepEqual(tokens.slice(-4).map(n=>n.operator),['Q','rg','re','f']);
    assert.equal(page.images.length,1);
    probe(275,75,red);
    probe(60,80,[9,9,9],10);
    probe(200,80,[210,210,210],12);
    return {spans:image.spans,bytes:[...data]};
  },[],(a,op,tag)=>{
    if(op==='BI') return wrongOperands(a,op,tag);
    const node=content(a,stream).nodes.find(n=>n.operator==='BI');
    const span=node.inlineImage.spans[op.toLowerCase()];
    const value=a.model.resolve(stream);
    const changed=Buffer.from(value.data);
    changed.fill(32,span.start,span.end);
    const raw=store(tag,fixture(a.model,{objects:[{ref:stream,value:{...value,data:changed}}]}));
    const bad=strict(raw);
    const tokens=content(bad,stream);
    const issues=validate(tokens);
    assert.ok(issues.some(d=>d.code==='pdf-content.incomplete-inline-image') || tokens.opaque,
      JSON.stringify([issues,tokens.nodes.map(n=>n.operator)]));
    return {sha256:sha(raw),issues,opaque:tokens.opaque,span};
  });
});

const form=(commands,extra={})=>streamValue(commands,{Type:name('XObject'),Subtype:name('Form'),BBox:[0,0,90,90],...extra});
const scopes=[
  {ref:resources,value:dict({...props.entries,XObject:dict({Tile:ref(11),Layer:ref(12)})})},
  {ref:ref(11),value:streamValue('\0\0\xff',{Type:name('XObject'),Subtype:name('Image'),
    Width:1,Height:1,ColorSpace:name('DeviceRGB'),BitsPerComponent:8})},
  {ref:ref(12),value:form('/AbsoluteColorimetric ri /Half gs /Tile Do',{
    Matrix:[1,0,0,1,15,25],Resources:dict({XObject:dict({Tile:ref(13)}),
      ExtGState:dict({Half:dict({Type:name('ExtGState'),ca:.25,CA:1})})})})},
  {ref:ref(13),value:form('1 0 0 rg 0 0 70 75 re f',{Matrix:[1,0,0,1,4,6],Resources:dict({})})}
];
test('S07 nested resources use local name bindings, intent and alpha',async()=>{
  await run('scope',['ri','gs','Do'],flag=>'q 70 0 0 70 30 50 cm /Tile Do Q /RelativeColorimetric ri /Half gs '+
    'q 1 0 0 1 '+(flag?170:120)+' 30 cm /Layer Do Q 1 0 0 rg 350 50 80 80 re f',
    async(page,probe,base,tokens,a)=>{
      const invocations=page.operations.filter(o=>o.operator==='Do');
      assert.deepEqual(invocations.map(o=>o.operands[0]),['/Tile','/Layer','/Tile']);
      assert.equal(page.images[0].width,1);
      assert.deepEqual(page.images[0].definition,{objectNumber:11,generationNumber:0});
      assert.deepEqual(page.images[0].transform,[70,0,0,70,30,50]);
      assert.equal(invocations[2].scope.resources.at(-1).objectNumber,12);
      const nested=page.operations.find(o=>o.operator==='f' && o.scope.resources.length);
      assert.deepEqual(nested.scope.resources.map(r=>r.objectNumber),[12,13]);
      assert.deepEqual(page.renderOps.filter(r=>r.type==='setGraphicsAlpha').map(r=>r.fillAlpha),[.5,.25]);
      assert.deepEqual(page.renderOps.filter(r=>r.type==='setRenderingIntent').map(r=>r.intent),['RelativeColorimetric','AbsoluteColorimetric']);
      probe(55,75,blue);probe(220,95,[255,191,191]);probe(182,94,white);probe(375,100,pink);
      const object=a.model.resolve(ref(12));
      const cycle=apply(a,{objects:[{ref:ref(12),value:editResources(object)}]});
      const cycleFile=store('scope-cycle',compile(cycle));
      await assert.rejects(()=>reopen('scope-cycle.pdf',cycleFile),{code:'PDF_CONTENT_CYCLE',stage:'form'});
      return {invocations,nested,cycle:sha(cycleFile)};
    },scopes);
});
function editResources(object) {
  const entries=object.dict.entries;
  return {...object,dict:dict({...entries,Resources:dict({...entries.Resources.entries,XObject:dict({Tile:ref(12)})})})};
}
test('S07 nested marked content, points and property resources',async()=>{
  await run('marked',['MP','DP','BMC','BDC','EMC'],flag=>[
    '/Chapter BMC /Anchor MP /Span /Description BDC /Label << /MCID 7 >> DP',
    '1 0 0 rg 25 75 100 100 re f EMC /Second << /MCID 9 /ActualText',
    flag?'(Two)':'(Before)','>> BDC 0 0 1 rg 175 75 100 100 re f EMC EMC',
    '0 0 0 rg 325 75 100 100 re f',
  ].join(' '),(page,probe,base)=>{
    save('marked-snapshot',{ops:page.operations,marked:page.markedContent,text:page.textItems.map(i=>i.text)});
    const target=page.operations.filter(n=>n.category==='marked-content');
    assert.deepEqual(target.map(n=>n.operator),['BMC','MP','BDC','DP','EMC','BDC','EMC','EMC']);
    assert.deepEqual(target[1].operands,['/Anchor']);
    assert.deepEqual(target[2].operands,['/Span','/Description']);
    assert.deepEqual(page.markedContent.map(n=>[n.tag,n.mcid,n.actualText]),
      [['Span',4,'Alt'],['Label',7,undefined],['Second',9,'Two']]);
    assert.equal(base.markedContent.at(-1).actualText,'Before');
    assert.deepEqual(page.textItems.map(i=>i.text).sort(),['Alt','Two']);
    probe(80,100,red);probe(195,100,blue);probe(380,100,black);
    return page.markedContent;
  });
});
test('S07 unknown operators only suppressed within balanced compatibility sections',async()=>{
  await run('compatibility',['BX','EX'],flag=>
    'BX 3 XXFuture BX 9 XXNested EX 12 XXFuture EX 1 0 0 rg 35 40 80 90 re f BT /Face 40 Tf 1 0 0 1 '+
    (flag?180:135)+' 100 Tm (AA) Tj ET',(page,probe,base)=>{
    const unknown=page.operations.filter(n=>!n.supported);
    assert.deepEqual(unknown.map(n=>n.operator),['XXFuture','XXNested','XXFuture']);
    assert.ok(unknown.every(n=>n.ignoredInCompatibility));
    assert.equal(page.textItems[0].text,'AA');
    assert.equal(page.textItems[0].x,180);
    assert.equal(base.textItems[0].x,135);
    probe(70,90,red);probe(185,110,red);
    return unknown;
  },fontObjects,async(a,op,tag)=>{
    const inside=op==='BX' ? '3 XXFuture BX 9 XXNested EX' : 'BX 3 XXFuture EX 9 XXNested';
    const commands=inside+' BT /Face 40 Tf 1 0 0 1 180 100 Tm (AA) Tj ET';
    const bytes=store(tag,fixture(a.model,{objects:[{ref:stream,value:streamValue(commands)}]}));
    const problem=validate(content(strict(bytes),stream));
    assert.deepEqual(problem.map(d=>[d.code,d.operator]),[['pdf-content.unsupported-operator',op==='BX'?'XXFuture':'XXNested']]);
    const page=(await reopen(tag+'.pdf',bytes)).pages[0];
    assert.equal(page.diagnostics.length,1);
    assert.equal(page.textItems[0].text,'AA');
    return {sha256:sha(bytes),problem};
  });
});
test('S07 Type 3 metrics, colored and stencil glyphs use independent ink',async()=>{
  const objects=[
    {ref:resources,value:dict({...props.entries,Font:dict({Stencil:ref(11)})})},
    {ref:ref(11),value:dict({...atlas.model.resolve(ref(10)).entries,CharProcs:dict({A:ref(12),B:ref(13)})})},
    {ref:ref(12),value:atlas.model.resolve(ref(11))},
    {ref:ref(13),value:atlas.model.resolve(ref(12))}
  ];
  await run('glyphs',[],flag=>(flag?'0 0 1':'0 1 0')+' rg BT /Stencil 100 Tf 1 0 0 1 40 100 Tm (AB) Tj (A) Tj ET 260 100 70 50 re f',
    async(page,probe,base,tokens,a)=>{
      const metrics=page.operations.filter(op=>op.operator==='d0'||op.operator==='d1');
      assert.deepEqual(metrics.map(op=>[op.operator,op.operands,op.scope.resources.at(-1).objectNumber]),[
        ['d0',[600,0],12],['d1',[640,0,102,100,535,610],13],['d0',[600,0],12]]);
      assert.deepEqual(page.textItems.map(t=>[t.text,t.x,t.width]),[['AB',40,124],['A',164,60]]);
      probe(65,125,[191,41,46]);probe(125,125,blue);probe(190,125,[191,41,46]);probe(295,125,blue);
      probe(108,125,white);probe(155,125,white);probe(130,164,white);
      const result=[];
      for (const [which,code,body] of [
        [12,'width','570 0 d0 100 100 450 500 re f'],
        [13,'color','640 0 102 100 535 610 d1 1 0 0 rg 102 100 433 510 re f'],
        [13,'bounds','640 0 535 610 102 100 d1 102 100 433 510 re f'],
        [13,'metrics','0 1 0 rg 640 0 102 100 535 610 d1 102 100 433 510 re f'],
      ]) {
        const raw=store('glyphs-'+code,fixture(a.model,{objects:[{ref:ref(which),value:streamValue(body)}]}));
        const p=(await reopen('glyphs-'+code+'.pdf',raw)).pages[0];
        const issue=p.diagnostics.find(d=>d.code==='pdf-content.type3-'+code);
        assert.ok(issue,code+JSON.stringify(p.diagnostics));
        if (code==='color') {
          const pixels=await raster(p,'glyphs-color');
          assert.deepEqual(rgb(pixels,125,125),blue);
          assert.deepEqual(rgb(pixels,295,125),blue);
        }
        result.push({which,code,issue,sha256:sha(raw)});
      }
      return {fontInput,metrics,result};
    },objects);
  const meta=JSON.parse(readFileSync(join(out,'glyphs.json')));
  for(const [op,number] of [['d0',12],['d1',13]]) {
    const ast=strict(readFileSync(join(out,'glyphs-saved.pdf')));
    const node=content(ast,ref(number)).nodes[0];
    assert.equal(node.operator,op);
    const id=targets[op];
    save(id,{id,tag:'glyphs',operator:op,index:0,nodeId:node.nodeId,span:node.sourceSpan,
      source:ast.objectNodes.get(number+' 0').source,input:meta.input,saved:meta.saved,
      malformed:meta.checks.result.filter(r=>r.which===number)});
  }
});

const gradient=dict({ShadingType:2,ColorSpace:name('DeviceRGB'),Coords:[150,70,300,70],
  Function:dict({FunctionType:2,Domain:[0,1],C0:[0,0,1],C1:[1,0,0],N:1}),Extend:[true,true]});
test('S07 axial shading extends on both sides only inside the pending clip',async()=>{
  await run('gradient',['sh'],flag=>'q 100 55 '+(flag?'250':'150')+' 100 re W n /Ramp sh Q',
    (page,probe,base)=>{
      const commands=page.renderOps;
      const clip=commands.findIndex(t=>t.type==='clip');
      const shade=commands.findIndex(t=>t.type==='paintShading');
      assert.ok(clip>0 && shade>clip);
      assert.deepEqual(page.operations.find(o=>o.operator==='sh').operands,['/Ramp']);
      probe(80,90,white);probe(110,90,blue);probe(225,90,[128,0,128],5);
      probe(330,90,red);probe(365,90,white);
      return {gradient,clip,shade};
    },[{ref:resources,value:dict({...props.entries,Shading:dict({Ramp:ref(11)})})},{ref:ref(11),value:gradient}]);
});

test('S07 tiling and separation colors retain separate fill and stroke spaces',async()=>{
  const spot=[name('Separation'),name('XXRed'),name('DeviceRGB'),
      dict({FunctionType:2,Domain:[0,1],C0:[1,1,1],C1:[1,0,0],N:1})];
  const pattern=streamValue('0 0 1 rg 0 0 10 20 re f',{Type:name('Pattern'),PatternType:1,PaintType:1,TilingType:1,
    BBox:[0,0,20,20],XStep:20,YStep:20,Resources:dict({})});
  await run('space',['CS','cs','SC','SCN','sc','scn'],flag=>[
    '8 w /DeviceRGB CS 0 0 1 SC /DeviceRGB cs 1 0 0 sc 40 75 100 100 re B',
    '/Pattern cs /Tile scn /Spot CS 1 SCN 190 75 100 100 re B',
    '/Pattern CS /Tile SCN /Spot cs',flag?'1 scn':'0.5 scn','340 75 100 100 re B',
  ].join(' '),(page,probe)=>{
    const codes=page.operations.filter(o=>o.category==='color'&&!o.scope.resources.length);
    save('space-ops',{codes,ops:page.renderOps});
    assert.deepEqual(codes.map(o=>o.operator),['CS','SC','cs','sc','cs','scn','CS','SCN','CS','SCN','cs','scn']);
    assert.deepEqual(codes.map(o=>o.operands),[['/DeviceRGB'],[0,0,1],['/DeviceRGB'],[1,0,0],
      ['/Pattern'],['/Tile'],['/Spot'],[1],['/Pattern'],['/Tile'],['/Spot'],[1]]);
    probe(40,125,blue);probe(95,125,red);probe(190,125,red);probe(205,125,blue);probe(215,125,white);
    probe(385,75,blue);probe(400,125,red);
    return {codes};
  },[{ref:resources,value:dict({...props.entries,ColorSpace:dict({Spot:spot}),Pattern:dict({Tile:ref(11)})})},
    {ref:ref(11),value:pattern}],(a,op,tag)=>{
    if(op==='CS'||op==='cs')return wrongOperands(a,op,tag);
    const value=a.model.resolve(stream),node=content(a,stream).nodes.find(o=>o.operator===op);
    const src=value.data.toString('latin1');
    const invalid=src.slice(0,node.sourceSpan.start)+'(malformed) '+op+src.slice(node.sourceSpan.end);
    const raw=store(tag,fixture(a.model,{objects:[{ref:stream,value:streamValue(invalid)}]}));
    const issue=validate(content(strict(raw),stream)).find(d=>d.operator===op);
    assert.equal(issue?.code,'pdf-content.operand-type');
    return {sha256:sha(raw),issue};
  });
});
