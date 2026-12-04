import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { createCanvas, DOMMatrix, Image, loadImage } from '@napi-rs/canvas';

const [action, fixtureArgument, outputArgument] = process.argv.slice(2);
assert.ok(['generate','verify'].includes(action) && fixtureArgument);
const fixtures = resolve(fixtureArgument);
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const root = join(tree,'node_modules/@mokrew');
const load = path => import(pathToFileURL(join(root,path)).href);
const runtime = 'growth.document.pdf/dist/engine/pdfRuntime/';
const { createPdfFile, writePdfWithFullCrossReference } = await load(runtime+'document/pdfIncrementalUpdate.js');
const { parsePdfDocumentModel } = await load(runtime+'document/pdfDocumentModel.js');
const { rewritePdfDocument } = await load(runtime+'document/pdfFullRewrite.js');
const { extractPdfLogicalStructure } = await load(runtime+'document/pdfLogicalStructure.js');
const { createPdf2DocumentSession } = await load(runtime+'editing/pdfDocumentSession.js');
const { createPdfPreviewDocumentSource } = await load(runtime+'pdfEngine.js');
const { renderPdfPageToCanvas } = await load('document/dist/canvas/pdfCanvasDevice.js');
const files = ['pdf20-observatory-layout-attributes.pdf','pdf17-observatory-print-checkbox.pdf'];
const named = value => ({ kind:'name',value });
const dict = entries => ({ kind:'dict',entries });
const stream = (text, entries = {}) => ({ kind:'stream',data:Buffer.from(text),dict:dict(entries) });
const attr = (owner,entries) => dict({ O:named(owner), ...entries });
const hash = bytes => createHash('sha256').update(bytes).digest('hex');
const width=432, height=408;
const title='Observatory shift register';

function generate(version) {
  const modern=version==='2.0';
  const records=[];
  const contents=[];
  const marked=[];
  function add(value) {
    const ref={kind:'ref',objectNumber:records.length+1,generationNumber:0};
    records.push({ref,value});
    return ref;
  }
  function set(ref,value) {records[ref.objectNumber-1].value=value;}
  const catalog=add(null), pages=add(null), page=add(null), structure=add(null);
  const namespace=modern ? add(dict({Type:named('Namespace'),NS:'http://iso.org/pdf2/ssn'})) : undefined;
  const ns=namespace ? {NS:namespace} : {};
  function element(parent,role,extra={},paint) {
    const ref=add(dict({Type:named('StructElem'),S:named(role),P:parent,Pg:page,...ns,...extra}));
    if (paint) {
      records[ref.objectNumber-1].value.entries.K=marked.push(ref)-1;
      contents.push('/'+role+' <</MCID '+(marked.length-1)+'>> BDC\n'+paint+'\nEMC');
    }
    return ref;
  }
  function kids(parent, refs) {records[parent.objectNumber-1].value.entries.K=refs;}
  const document=element(structure,'Document');
  const text=(value,x,y,size=12)=>'BT /F '+size+' Tf '+x+' '+y+' Td ('+value.replace(/[()\\]/gu,'\\$&')+') Tj ET';
  const ink='.11 .19 .30 rg';
  const heading=element(document,'H1',{},ink+'\n'+text(title,30,369,23));
  const checkbox=element(document,'Form',{A:attr('PrintField',{Role:named('cb'),
    [modern?'Checked':'checked']:named('on'),Desc:'Inspection complete'})},
    'q .09 .41 .27 RG 2 w 29 327 12 12 re S 31 333 m 35 329 l 40 337 l S Q\n'+ink+'\n'+text('Inspection complete',47,328,13));
  const top=[heading,checkbox];
  const idPairs=[];
  if (modern) {
    const paragraph=element(document,'P',{A:attr('Layout',{WritingMode:named('LrTb'),StartIndent:8,EndIndent:12,
      TextIndent:7,LineHeight:16,Color:[.11,.19,.30]})},ink+'\n'+text('Reference: E = mc',45,287,13));
    const power=element(paragraph,'Span',{A:attr('Layout',{BaselineShift:5,TextPosition:named('Sup')})},ink+'\n'+text('2',151,292,9));
    const paragraphKids=records[paragraph.objectNumber-1].value.entries.K;
    kids(paragraph,[paragraphKids,power]);
    const ruby=element(document,'Ruby',{A:attr('Layout',{RubyAlign:named('Center'),RubyPosition:named('Before')})});
    const base=element(ruby,'RB',{A:attr('Layout',{TextDecorationColor:[.18,.44,.57],TextDecorationThickness:1,
      TextDecorationType:named('Underline')})},ink+'\n'+text('Sone',46,245,16)+'\n.18 .44 .57 RG 1 w 46 242 m 83 242 l S');
    const reading=element(ruby,'RT',{},ink+'\n'+text('soh-nay',46,259,10));
    kids(ruby,[base,reading]);
    const section=element(document,'Sect',{A:attr('Layout',{ColumnCount:2,ColumnGap:[28],ColumnWidths:[150,150]})});
    const observations=element(section,'P',{},ink+'\n'+text('Seeing stable',45,216));
    const actions=element(section,'P',{},ink+'\n'+text('Archive complete',223,216));
    kids(section,[observations,actions]);
    const headerBackground=[.82,.9,.94];
    const table=element(document,'Table',{A:attr('Table',{Summary:'Calibrations recorded this evening.'})});
    const header=element(table,'TR'), row=element(table,'TR');
    const cellLayout=attr('Layout',{BackgroundColor:headerBackground,BorderColor:[.18,.44,.57],
      BorderStyle:named('Solid'),BorderThickness:1,Padding:[6,6,6,6],BlockAlign:named('Middle'),
      TBorderStyle:named('Solid'),TPadding:[6,6,6,6]});
    const headerA=element(header,'TH',{ID:'equipment',A:[attr('Table',{Scope:named('Column'),Short:'Rig'}),cellLayout]},
      'q .82 .9 .94 rg .18 .44 .57 RG 1 w 30 159 186 25 re B Q\n'+ink+'\n'+text('Equipment',36,166));
    const headerB=element(header,'TH',{ID:'interval',A:[attr('Table',{Scope:named('Column'),Short:'Interval'}),cellLayout]},
      'q .82 .9 .94 rg .18 .44 .57 RG 1 w 216 159 186 25 re B Q\n'+ink+'\n'+text('Interval',222,166));
    const cellA=element(row,'TD',{A:attr('Table',{Headers:['equipment']})},ink+'\n'+text('Transit telescope',36,138));
    const cellB=element(row,'TD',{A:attr('Table',{Headers:['interval']})},ink+'\n'+text('4 minutes',222,138));
    kids(header,[headerA,headerB]); kids(row,[cellA,cellB]); kids(table,[header,row]);
    idPairs.push(['equipment',headerA],['interval',headerB]);
    top.push(paragraph,ruby,section,table);
  }
  kids(document,top);
  set(structure,dict({ Type:named('StructTreeRoot'),K:document,ParentTree:add(dict({Nums:[0,marked]})),
    ParentTreeNextKey:1,...(namespace?{Namespaces:[namespace]}:{}),
    ...(idPairs.length?{IDTree:add(dict({Names:idPairs.flat()}))}:{}) }));
  const widths=[278,278,355,556,556,889,667,191,333,333,389,584,278,333,278,278,
    556,556,556,556,556,556,556,556,556,556,278,278,584,584,584,556,
    1015,667,667,722,722,667,611,778,722,278,500,667,556,833,722,778,
    667,778,722,667,611,722,667,944,667,667,611,278,278,278,469,556,
    333,556,556,500,556,556,278,556,556,222,222,500,222,833,556,556,
    556,556,333,500,278,556,500,722,500,500,500,334,260,334,584];
  const descriptor=add(dict({Type:named('FontDescriptor'),FontName:named('Helvetica'),Flags:32,
    FontBBox:[-166,-225,1000,931],ItalicAngle:0,Ascent:718,Descent:-207,CapHeight:718,StemV:88}));
  const font=add(dict({Type:named('Font'),Subtype:named('Type1'),BaseFont:named('Helvetica'),Encoding:named('WinAnsiEncoding'),
    FirstChar:32,LastChar:126,Widths:widths,FontDescriptor:descriptor}));
  set(page,dict({ Type:named('Page'),Parent:pages,MediaBox:[0,0,width,height],StructParents:0,
    Tabs:named('S'),Resources:dict({Font:dict({F:font})}),Contents:add(stream(contents.join('\n'))) }));
  set(pages,dict({Type:named('Pages'),Kids:[page],Count:1}));
  set(catalog,dict({ Type:named('Catalog'),Pages:pages,StructTreeRoot:structure,MarkInfo:dict({Marked:true}),Lang:'en-US' }));
  const info=add(dict({Title:title}));
  const id={kind:'hex-bytes',data:Buffer.from(hash(contents.join('\n')).slice(0,32),'hex')};
  return writePdfWithFullCrossReference(records,{Root:catalog,Info:info,ID:[id,id]},version);
}

const environmentBonds={requireById:id=>({
  'mokrew.trait.environment.filesystem':{existsSync,readFileSync},
  'mokrew.trait.environment.module':{createRequire},
})[id]};
const browserRuntime={window:{DOMException,DOMMatrix,Image},document:{createElement:()=>createCanvas(1,1)}};
function inspectTags(bytes,modern,edited) {
  const model=parsePdfDocumentModel(bytes);
  const {elements}=extractPdfLogicalStructure(model);
  const form=elements.find(row=>row.type==='Form');
  assert.equal(form.attributes[0].values.Desc,'Inspection complete');
  assert.equal(form.attributes[0].values[modern?'Checked':'checked'],'on');
  const heading=elements.find(row=>row.type==='H1');
  assert.equal(heading.alternateDescription,edited?'Verified observatory shift register':undefined);
  if (modern) {
    const table=elements.find(row=>row.type==='Table');
    assert.equal(table.attributes[0].values.Summary,'Calibrations recorded this evening.');
    assert.deepEqual(elements.find(row=>row.type==='Sect').attributes[0].values.ColumnWidths,[150,150]);
    assert.equal(elements.find(row=>row.type==='Span').attributes[0].values.TextPosition,'Sup');
    assert.equal(elements.find(row=>row.type==='Ruby').attributes[0].values.RubyPosition,'Before');
    const cell=elements.find(row=>row.type==='TD');
    assert.deepEqual(cell.attributes[0].values.Headers,edited?['interval','equipment']:['equipment']);
  }
  return elements;
}

async function render(path, bytes, modern) {
  const preview=await createPdfPreviewDocumentSource(path,bytes,{environmentBonds}).createPreviewSnapshot(id=>id,{pageOffset:0,pageLimit:1});
  assert.match(preview.pages[0].textItems.map(item=>item.text).join(' '),/Inspection complete/);
  const canvas=createCanvas(1,1);
  await renderPdfPageToCanvas({canvas,page:preview.pages[0],renderResources:preview.renderResources,scale:1,browserRuntime,sharedImageCache:new Map()});
  const echo=canvas.toBuffer('image/png');
  const poppler=execFileSync('pdftoppm',['-png','-r','72','-singlefile',path],{stdio:['ignore','pipe','pipe']});
  const reference=await loadImage(poppler);
  const referenceCanvas=createCanvas(width,height);
  referenceCanvas.getContext('2d').drawImage(reference,0,0);
  for (const drawing of [canvas,referenceCanvas]) {
    const ctx=drawing.getContext('2d');
    function get(x,y) {return [...ctx.getImageData(x,height-y,1,1).data].slice(0,3);}
    assert.ok(get(29,332)[1]<160);
    if (modern) {
      const sample=get(112,176);
      assert.ok(sample[0]>195 && sample[2]>sample[1] && sample[1]>sample[0],String(sample));
    }
  }
  return {echo,poppler};
}

async function verify() {
  assert.ok(outputArgument);
  const output=resolve(outputArgument);
  mkdirSync(output,{recursive:true});
  const report=[];
  const root={kind:'ref',objectNumber:1,generationNumber:0};
  const catalog={ref:root,value:dict({Type:named('Catalog'),Version:named('2.0')})};
  const [first,revision]=parsePdfDocumentModel(createPdfFile([catalog],root,undefined,'1.7')).trailer.entries.ID;
  assert.equal(first.length,16);
  assert.equal(revision,first);
  for (const [index,file] of files.entries()) {
    const path=join(fixtures,file), original=readFileSync(path), modern=index===0;
    const elements=inspectTags(original,modern,false);
    const session=createPdf2DocumentSession(path,original);
    let bytes;
    try {
      const title=elements.find(row=>row.type==='H1');
      assert.equal(session.apply({kind:'pdf.setStructureElement',elementId:title.id,
        alternateDescription:'Verified observatory shift register'}).changed,true);
      if (modern) {
        const headers=elements.filter(row=>row.type==='TH').map(row=>row.id).reverse();
        assert.equal(session.apply({kind:'pdf.setStructureTableHeaders',elementId:elements.find(row=>row.type==='TD').id,headerIds:headers}).changed,true);
      }
      assert.equal(session.undo(),true);
      assert.equal(session.redo(),true);
      bytes=Buffer.from(session.save());
    } finally { session.close(); }
    const saved=join(output,file.replace('.pdf','-reopened.pdf'));
    writeFileSync(saved,bytes);
    assert.deepEqual(bytes.subarray(0,original.length),original);
    if (modern) {
      const originalModel=parsePdfDocumentModel(original);
      const originalId=originalModel.trailer.entries.ID;
      for (const version of [bytes,rewritePdfDocument(originalModel).bytes]) {
        const ids=parsePdfDocumentModel(version).trailer.entries.ID;
        assert.equal(ids[0],originalId[0]);
        assert.notEqual(ids[1],originalId[1]);
      }
    }
    inspectTags(bytes,modern,true);
    const before=await render(path,original,modern);
    const after=await render(saved,bytes,modern);
    assert.equal(hash(after.echo),hash(before.echo));
    assert.equal(hash(after.poppler),hash(before.poppler));
    writeFileSync(join(output,file+'.echo.png'),after.echo);
    writeFileSync(join(output,file+'.poppler.png'),after.poppler);
    report.push({file,version:modern?'2.0':'1.7',sourceSha256:hash(original),reopenedSha256:hash(bytes),
      echo:hash(after.echo),poppler:hash(after.poppler)});
  }
  writeFileSync(join(output,'layout-attributes.json'),JSON.stringify(report,null,2)+'\n');
}

if (action==='generate') {
  mkdirSync(fixtures,{recursive:true});
  files.forEach((file,index)=>writeFileSync(join(fixtures,file),generate(index===0?'2.0':'1.7')));
} else await verify();
