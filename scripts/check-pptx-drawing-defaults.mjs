// IS-06. Test source construction is deliberately separate from the real
// session commands, history, two archive modes and cold AST observations.
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';

const fixtures = resolve(process.argv[2] ?? join(process.env.MOKREW_TEST1_DIR ?? '../../test_echo_code/test1','__echoink_document_fixtures__/pptx'));
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-drawing-defaults');
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const load = path => import(pathToFileURL(join(tree,'node_modules/@mokrew',path)));
const { createPptxDocumentSession } = await load('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const { effectivePptxRun } = await load('growth.document.pptx/dist/engine/pptxRuntime/ast/textCascade.js');
const { effectivePptxBodyProperties } = await load('growth.document.pptx/dist/engine/pptxRuntime/ast/textBody.js');
const { readArchiveText, writeArchiveText, readOoxmlArchive, writeOoxmlArchive } = await load('document/dist/opc/opc/package.js');
const { childOoxmlElements, findOoxmlElements, getOoxmlAttribute, parseOoxmlXml, serializeOoxmlXml,
  ooxmlElement, ooxmlName, setOoxmlAttribute } = await load('document/dist/opc/ooxml/xmlAst.js');
const { validateOoxmlSchema } = await load('document/dist/opc/ooxml/schemaValidation.js');
const sha = data => createHash('sha256').update(data).digest('hex');
const att = (node,key) => getOoxmlAttribute(node,'',key);
const plain = key => ooxmlName('',key,'');
mkdirSync(output,{recursive:true});

const slidePart = 'ppt/slides/slide1.xml', dataPart = 'ppt/diagrams/data1.xml';
const samples = [
  ['P225','strict','drawing'], ['P227','transitional','drawing'],
  ['P192','strict','diagram'], ['P193','transitional','diagram'],
];
const body = {
  vertOverflow:['overflow','clip'],horzOverflow:['overflow','clip'],vert:['horz','vert270'],wrap:['square','none'],
  lIns:['91440','12700'],rIns:['91440','38100'],tIns:['45720','25400'],bIns:['45720','50800'],
  numCol:['1','2'],spcCol:['0','12700'],rtlCol:['false','true'],fromWordArt:['false','true'],
  anchor:['t','ctr'],anchorCtr:['false','true'],forceAA:['false','true'],compatLnSpc:['false','true'],
};
function fields(strict,diagram) {
  if (diagram) return {prSet:{coherent3DOff:['false','true'],phldr:['false','true']}};
  return {
    graphicFrame:{bwMode:['auto','gray']},ln:{algn:['ctr','in']},
    headEnd:{w:['med','sm'],len:['med','lg']},tailEnd:{w:['med','lg'],len:['med','sm']},
    lin:{ang:['0','1080000'],scaled:['1','0']},path:{path:['shape','circle']},rPr:{noProof:['0','1']},
    bodyPr:{...body,...(strict ? {rot:['0','900000'],spcFirstLastPara:['false','true']} : {})},
  };
}
function locate(xml,diagram,create = false) {
  const root = childOoxmlElements(xml)[0], ns = root.name.namespaceUri;
  const search = (node,tag,n = ns) => findOoxmlElements(node,n,tag);
  if (diagram) return {prSet:search(root,'prSet')[0]};
  const shape = id => search(root,'sp').find(node => att(search(node,'cNvPr')[0],'id')===id);
  const a = search(shape('2'),'spPr')[0].children.find(c=>c.kind==='element').name.namespaceUri;
  const draw = (owner,tag) => search(owner,tag,a)[0];
  const line = draw(shape('2'),'ln');
  if (create) {
    const element = (key, attributes = {}, children = []) => ooxmlElement(ooxmlName('a',key,a),
      Object.entries(attributes).map(([k,v])=>({name:plain(k),value:v})), children);
    for (const [id,kind] of [['2','lin'],['3','path']]) {
      const host = search(shape(id),'spPr')[0];
      const fill = draw(host,'noFill');
      assert.ok(host.children.includes(fill));
      const stops = element('gsLst',{},['1C4E80','F1BB45'].map((val,i)=>element('gs',{pos:i*100+'%'},[element('srgbClr',{val})])));
      fill.name = ooxmlName('a','gradFill',a);
      fill.children = [stops,element(kind)];
    }
    line.children = [element('solidFill',{},[element('srgbClr',{val:'0564AB'})]),element('headEnd',{type:'triangle'}),element('tailEnd',{type:'oval'})];
    setOoxmlAttribute(line,plain('w'),'25400');
  }
  return {graphicFrame:search(root,'graphicFrame')[0],ln:line,headEnd:draw(line,'headEnd'),tailEnd:draw(line,'tailEnd'),
    lin:draw(shape('2'),'lin'),path:draw(shape('3'),'path'),rPr:draw(shape('2'),'rPr'),bodyPr:draw(shape('2'),'bodyPr')};
}
function exercise(controls,hosts,mode,write) {
  const raw = {};
  for (const [tag,entries] of Object.entries(controls)) for (const [name,pair] of Object.entries(entries)) {
    const expected = pair[mode], target = hosts[tag];
    assert.ok(target,tag);
    if (write) setOoxmlAttribute(target,plain(name),expected);
    assert.equal(att(target,name),expected,tag+'.'+name);
    raw[tag+'.'+name] = expected ?? null;
  }
  return raw;
}
function inspect(doc,diagram,strict,identity,other) {
  const page = doc.ast().presentation.slides[0];
  if (diagram) {
    const node = page.elements.find(o=>o.type==='diagram').diagram.nodes.find(n=>n.id===identity);
    assert.equal(node.placeholder,other);
    assert.equal(node.coherent3DOff,other);
    return {placeholder:node.placeholder,coherent3DOff:node.coherent3DOff};
  }
  const frame = page.elements.find(o=>o.id===identity);
  const drawing = page.elements.find(o=>o.id==='2');
  const radial = page.elements.find(o=>o.id==='3');
  const paragraph = drawing.textBody.paragraphs[0];
  const proof = effectivePptxRun(paragraph,paragraph.runs[0]);
  const p = effectivePptxBodyProperties(drawing.textBody.properties,strict);
  const properties = {
    bwMode:frame.blackWhiteMode,align:drawing.line.alignment,head:drawing.line.headEnd,tail:drawing.line.tailEnd,
    angle:drawing.fill.angle,scaled:drawing.fill.scaled,path:radial.fill.path.type,noProof:proof.values.noProof,
    body:[p.verticalOverflow,p.horizontalOverflow,p.vertical,p.wrap,p.leftInset,p.topInset,p.rightInset,p.bottomInset,
      p.columns,p.columnSpacing,p.rightToLeftColumns,p.fromWordArt,p.anchor,p.anchorCenter,p.forceAntiAlias,p.compatibleLineSpacing,
      ...(strict?[p.rotation,p.spaceFirstLastParagraph]:[])],
  };
  assert.deepEqual(properties,{
    bwMode:other?'gray':'auto',align:other?'in':'ctr',
    head:{type:'triangle',width:other?'sm':'med',length:other?'lg':'med'},
    tail:{type:'oval',width:other?'lg':'med',length:other?'sm':'med'},
    angle:other?18:0,scaled:!other,path:other?'circle':'shape',noProof:other,
    body:other?['clip','clip','vertical-270','none',1,2,3,4,2,1,true,true,'middle',true,true,true,...(strict?[15,true]:[])]
      :['overflow','overflow','horizontal','square',7.2,3.6,7.2,3.6,1,0,false,false,'top',false,false,false,...(strict?[0,false]:[])],
  });
  return properties;
}

for (const [source,family,domain] of samples) test('IS-06 ' + source,()=>{
  const strict = family==='strict', diagram = domain==='diagram';
  const name = diagram ? 'xsd-chart-drawing-and-diagram/pptx-v004-'+family+'-chart-drawing-and-diagram.pptx'
    : 'xsd-specialized-owners/pptx-v004-'+family+'-specialized-drawing-owners.pptx';
  const inputPath = join(fixtures,'regressions',name);
  const original = readFileSync(inputPath);
  const part = diagram ? dataPart : slidePart;
  const controls = fields(strict,diagram);
  const records = [];
  for (const [mode,key] of [[-1,'absent'],[0,'explicit'],[1,'alternate']]) {
    const archive = readOoxmlArchive(original);
    const xml = parseOoxmlXml(readArchiveText(archive,part),part);
    const hosts = locate(xml,diagram,true);
    const raw = exercise(controls,hosts,mode,true);
    const identity = diagram ? att(findOoxmlElements(xml,hosts.prSet.name.namespaceUri,'pt')
      .find(pt=>childOoxmlElements(pt).includes(hosts.prSet)),'modelId')
      : att(findOoxmlElements(hosts.graphicFrame,hosts.graphicFrame.name.namespaceUri,'cNvPr')[0],'id');
    writeArchiveText(archive,part,serializeOoxmlXml(xml));
    const input = writeOoxmlArchive(archive);
    const doc = createPptxDocumentSession(inputPath,input);
    try {
      const read = session => inspect(session,diagram,strict,identity,mode===1);
      const effective = read(doc);
      if (mode===0) assert.deepEqual(effective,records[0].effective);
      const record = {key,sha256:sha(input),raw,identity,effective,writes:[]};
      const [first,second] = doc.ast().presentation.slides;
      const d = first.elements.find(o=>o.type==='diagram');
      const label = 'IS-06 ' + source + ' ' + key;
      const commands = [
        {kind:'presentation.setSlideHidden',slideId:second.id,hidden:!second.hidden},
        diagram ? {kind:'presentation.setDiagramNodeText',slideId:first.id,shapeId:d.id,nodeId:d.diagram.nodes.find(n=>n.editable).id,text:label}
          : {kind:'presentation.setShapeName',slideId:first.id,shapeId:'2',name:label},
      ];
      for (const [n,command] of commands.entries()) {
        const before = doc.ast().presentation;
        assert.equal(doc.apply(command).changed,true);
        const staged = doc.ast().presentation;
        assert.ok(doc.undo()); assert.deepEqual(doc.ast().presentation,before);
        assert.ok(doc.redo()); assert.deepEqual(doc.ast().presentation,staged);
        assert.deepEqual(read(doc),effective);
        assert.equal(doc.state().legacyFallbackCount,0);
        for (const archiveMode of ['incremental','full']) {
          const file = source+'-'+key+'-'+n+'-'+archiveMode+'.pptx', path = join(output,file);
          writeFileSync(path,doc.serialize({archiveMode}));
          const saved = readFileSync(path), result = readOoxmlArchive(saved);
          const after = readArchiveText(result,part);
          assert.equal(readArchiveText(archive,part)===after,n===0);
          exercise(controls,locate(parseOoxmlXml(after,part),diagram),mode,false);
          const validated = validateOoxmlSchema(result,[{path:part,contentType:'application/xml'}],family);
          assert.equal(validated.checkedParts,1);
          assert.equal(validated.invalidParts,0,JSON.stringify(validated.issues));
          const cold = createPptxDocumentSession(path,saved);
          try {
            assert.deepEqual(read(cold),effective);
            const [page,other] = cold.ast().presentation.slides;
            assert.equal(other.hidden,!second.hidden);
            if (n) {
              const shape = page.elements.find(o=>o.id===command.shapeId);
              assert.equal(diagram ? shape.diagram.nodes.find(n=>n.id===command.nodeId).text : shape.name,label);
            }
          } finally {cold.close()}
          record.writes.push({file,command,sha256:sha(saved)});
        }
      }
      records.push(record);
    } finally {doc.close()}
  }
  writeFileSync(join(output,source+'.json'),JSON.stringify({source,family,name,sourceSha256:sha(original),part,records})+'\n');
});
