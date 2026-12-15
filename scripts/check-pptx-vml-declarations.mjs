// VML is an inert, preserved Transitional drawing. Exercise the actual desktop
// package profile and import commands without running controls or opening links.
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {join,resolve} from 'node:path';
import {readFileSync,writeFileSync,readdirSync} from 'node:fs';
import {test} from 'node:test';
import {pathToFileURL} from 'node:url';

const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const load=path=>import(pathToFileURL(join(tree,'node_modules/@mokrew',path)));
const runtime='growth.document.pptx/dist/engine/pptxRuntime/';
const {createPptxDocumentSession}=await load(runtime+'session.js');
const {validatePptxSchema}=await load(runtime+'presentation/packageInspection.js');
const {readOoxmlArchive,readArchiveText,writeArchiveText}=await load('document/dist/opc/opc/package.js');
const fixtures=resolve(process.argv[2]??join(process.env.MOKREW_TEST1_DIR??'../../test_echo_code/test1','__echoink_document_fixtures__/pptx'));
const out=resolve(process.argv[3]??'dist/test-results/pptx-vml-declarations');
const json=name=>JSON.parse(readFileSync(join(out,name+'.json')));
const record=(name,value)=>writeFileSync(join(out,name+'.json'),JSON.stringify(value)+'\n');
const sha=data=>createHash('sha256').update(data).digest('hex');
const editions=['ecma-2016','iso-2026'];
const corpus=json('index');
const frozen=row=>{
  const bytes=readFileSync(join(fixtures,row.source));
  assert.equal(sha(bytes),row.sha256);
  return bytes;
};

async function inspect(doc,part) {
  const reports=[];
  for (const edition of editions) {
    const data=await doc.validateSchema({part,edition,purpose:'source'});
    assert.equal(data.invalidParts,0,JSON.stringify(data.issues.slice(0,2)));
    assert.equal(data.checkedParts,1);
    assert.deepEqual(data.checked,[part]);
    assert.equal(data.vml.checkedParts,1);
    assert.ok(data.vml.roots>0);
    assert.ok(data.vml.samples[0].schemaFiles.includes('vml-main.xsd'));
    reports.push({edition,...data.vml.samples[0]});
  }
  return reports;
}

function visibleDrawing(slide,part) {
  return slide.legacy?.drawings?.find(row=>row.partPath===part);
}

async function preserve(row,bytes,mode) {
  const name=mode+'-'+row.id;
  const doc=createPptxDocumentSession(name+'.pptx',bytes);
  const before=doc.ast(), pages=before.presentation.slides;
  const page=pages.find(s=>visibleDrawing(s,row.part))??pages[0];
  const entry={part:row.part,sha256:sha(bytes),drawing:row.drawing,writes:[]};
  try {
    entry.reports=await inspect(doc,row.part);
    const command={kind:'presentation.setSlideHidden',slideId:page.id,hidden:!page.hidden};
    entry.command=command;
    assert.equal(doc.apply(command).changed,true);
    const changed=doc.ast();
    assert.ok(doc.undo());assert.equal(doc.ast(),before);
    assert.ok(doc.redo());assert.equal(doc.ast(),changed);
    assert.equal(doc.state().legacyFallbackCount,0);
    for (const archiveMode of ['incremental','full']) {
      const filename=name+'-'+archiveMode+'.pptx',file=join(out,filename);
      writeFileSync(file,doc.serialize({archiveMode}));
      const data=readFileSync(file);
      assert.equal(sha(readOoxmlArchive(data).get(row.part)),row.drawing);
      const cold=createPptxDocumentSession(file,data);
      try {
        const saved=cold.ast().presentation.slides.find(s=>s.id===page.id);
        assert.equal(saved.hidden,command.hidden);
        assert.deepEqual(visibleDrawing(saved,row.part),visibleDrawing(page,row.part));
        const reports=await inspect(cold,row.part);
        entry.writes.push({filename,sha256:sha(data),part:row.part,reports});
      } finally {cold.close()}
    }
  } finally {doc.close()}
  record(name+'-results',entry);
}

for (const row of corpus.files) test('VML source '+row.id,()=>preserve(row,frozen(row),'source'));
for (const path of readdirSync(out).filter(p=>/^P\d{3}\.json$/u.test(p)).sort()) {
  const {anchor,probes,files}=json(path.slice(0,-5));
  const first=readFileSync(join(out,files[0].file));
  const {id,part}=anchor;
  test('VML declarations '+id,async()=>{
    const entries=readOoxmlArchive(first),checks=[];
    const rel=part.replace(/([^/]+)$/u,'_rels/$1.rels');
    const links=readArchiveText(entries,rel);
    assert.ok(!links.includes('rWrongKind'));
    const extra='<Relationship xmlns="http://schemas.openxmlformats.org/package/2006/relationships" '
      +'Id="rWrongKind" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" '
      +'TargetMode="External" Target="https://example.invalid/unused"/>';
    const amended=links.replace(/<\/(?:\w+:)?Relationships>/u,extra+'$&');
    assert.notEqual(amended,links);
    writeArchiveText(entries,rel,amended);
    for (const {xml,...probe} of probes) {
      assert.equal(sha(xml),probe.sha256);
      writeArchiveText(entries,part,xml);
      const reports=[];
      for (const edition of editions) {
        const result=await validatePptxSchema(entries,{part,edition});
        const valid=result.invalidParts===0;
        const issue=result.issues[0];
        const fields={edition,valid,...(issue?{xpath:issue.xpath,code:issue.code,detail:issue.detail}:{})};
        reports.push(fields);
        assert.equal(valid,probe.valid,JSON.stringify({probe,fields}));
        if (!valid) {
          assert.ok(issue.xpath?.startsWith('/xml/'),JSON.stringify({probe,fields}));
          assert.ok(issue.code.startsWith('vml-'));
        }
      }
      checks.push({...probe,reports});
    }
    record(id+'-probes',checks);
  });
  for (const item of files) test('VML donor '+item.file,async()=>{
    const data=readFileSync(join(out,item.file)), label=item.file.slice(0,-5);
    assert.equal(sha(data),item.digest);
    await preserve({id:label,part,drawing:item.drawing},data,'preserve');
    const donor=createPptxDocumentSession(item.file,data);
    const doc=createPptxDocumentSession(anchor.source,frozen(anchor));
    const result={id,file:item.file,writes:[]};
    try {
      const pages=donor.ast().presentation.slides;
      const number=pages.findIndex(row=>visibleDrawing(row,part))+1;
      assert.ok(number>0);
      const source=visibleDrawing(pages[number-1],part);
      const previous=doc.ast();
      const position=previous.presentation.slides.length;
      const command={kind:'presentation.importSlides',position,slideNumbers:[number],theme:'source'};
      result.command=command;
      assert.ok(doc.apply({...command,dataBase64:data.toString('base64')}).changed);
      const changed=doc.ast();
      const copy=changed.presentation.slides[position].legacy.drawings[0];
      assert.notEqual(copy.partPath,part);
      assert.equal(copy.shapes.length,source.shapes.length);
      assert.ok(doc.undo());assert.equal(doc.ast(),previous);
      assert.ok(doc.redo());assert.equal(doc.ast(),changed);
      assert.equal(doc.state().legacyFallbackCount,0);
      for (const archiveMode of ['incremental','full']) {
        const filename='import-'+label+'-'+archiveMode+'.pptx',file=join(out,filename);
        writeFileSync(file,doc.serialize({archiveMode}));
        const bytes=readFileSync(file), entries=readOoxmlArchive(bytes);
        assert.equal(sha(entries.get(part)),anchor.drawing);
        assert.equal(sha(entries.get(copy.partPath)),item.drawing);
        const cold=createPptxDocumentSession(file,bytes);
        try {
          const imported=visibleDrawing(cold.ast().presentation.slides[position],copy.partPath);
          assert.deepEqual(copy,imported);
          const reports=await inspect(cold,copy.partPath);
          result.writes.push({filename,sha256:sha(bytes),part:copy.partPath,reports});
        } finally {cold.close()}
      }
    } finally {donor.close();doc.close()}
    record('import-'+label+'-results',result);
  });
}
