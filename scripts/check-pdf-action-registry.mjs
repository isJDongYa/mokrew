import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { mkdirSync,readFileSync,writeFileSync } from 'node:fs';
import { join,resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';

export const pdfActionFixtures=['pdf-64-passive-action-trigger-atlas.pdf','comparison-64-historical-pdf12-actions.pdf'];
const specifications={
  GoTo:'document-open',GoToR:'activate',GoToE:'activate',GoToDp:'activate',Launch:'activate',Thread:'activate',URI:'activate',
  Sound:'activate',Movie:'activate',Hide:'activate',Named:'step-backward',SubmitForm:'activate',ResetForm:'activate',
  ImportData:'activate',JavaScript:'before-close',SetOCGState:'activate',Rendition:'activate',Trans:'step-forward',
  GoTo3DView:'activate',RichMediaExecute:'activate',NOP:'activate',SetState:'after-action',
};
const fixture=resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const output=resolve(process.argv[3] ?? 'dist/test-results/pdf-action-registry');
const engine=resolve(process.env.MOKREW_PDF_RUNTIME ?? 'dist/tree/node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const load=file=>import(pathToFileURL(join(engine,file)).href);

function actionRows(report) {
  return report.actions.flatMap(row=>[row,...(row.continuations ?? []).flatMap(sequence=>{
    const action=(row.action.linkedActions ?? []).find(node=>node.id===sequence.action)?.action;
    return action ? [{trigger:{ ...row.trigger,event:sequence.event },action}] : [];
  })]);
}

test('PDF-V005 registers all ISO actions and PDF 1.2 historical types, including actual document trigger sites and chained actions',async()=>{
  const {parsePdfDocumentModel}=await load('document/pdfDocumentModel.js');
  const {extractPdfActionRegistry}=await load('document/pdfActionRegistry.js');
  const {createPdf2DocumentSession}=await load('editing/pdfDocumentSession.js');
  const {readPdfDocumentModel}=await load('pdfEngine.js');
  mkdirSync(output,{recursive:true});
  const matches = new Map();
  for (const [index, file] of pdfActionFixtures.entries()) {
    const source=join(fixture,file);
    const original=readFileSync(source);
    const parsed=parsePdfDocumentModel(original);
    const report=extractPdfActionRegistry(parsed);
    assert.equal(report.limited,false);
    assert.deepEqual(report.definitions.map(row=>row.type).sort(),Object.keys(specifications).sort());
    assert.equal(report.definitions.find(row=>row.type==='RichMediaExecute').extension,'ADBE ExtensionLevel 3');
    assert.equal(report.definitions.find(row=>row.type==='Sound').deprecated,'2.0');
    assert.equal(report.definitions.find(row=>row.type==='NOP').onlyVersion,'1.2');
    assert.equal(parsed.header.version,index===0?'2.0':'1.2');
    const rows=actionRows(report);
    for (const [type,event] of Object.entries(specifications)) {
      const found=rows.find(row=>row.action.type===type && row.trigger.event===event);
      if (found) matches.set(type,found);
    }
    if (index===0) {
      const events=new Set(report.actions.map(row=>row.trigger.event));
      for (const event of ['before-close','before-save','after-save','before-print','after-print','page-open','page-close',
        'pointer-enter','pointer-exit','pointer-down','pointer-up','focus','blur','page-visible','page-invisible',
        'keystroke','format-value','validate-value','calculate-value','step-forward','step-backward']) assert.ok(events.has(event),event);
      for (const scope of ['document','page','annotation','field','outline','name-tree','presentation'])
        assert.ok(report.actions.some(row=>row.trigger.scope===scope),scope);
      assert.ok(report.actions.some(row=>row.trigger.scope==='name-tree' && row.trigger.name==='Inspection open'));
      const opening=report.actions.find(row=>row.trigger.key==='OpenAction');
      assert.deepEqual(opening.continuations.map(({event,after,order})=>[event,after,order]),
        [['after-action',opening.action.id,1],['after-action',opening.action.id,2]]);
    }
    const rendered=await readPdfDocumentModel(file,parsed);
    assert.equal(rendered.pages.length,index===0?2:1);
    assert.ok(rendered.pages.every(page=>page.renderOps.length>10));
    const plot=(path,stem)=>{
      execFileSync(process.env.MOKREW_TEST_PDFTOPPM ?? 'pdftoppm',['-r','72','-png',path,join(output,stem)]);
      return readFileSync(join(output,stem+'-1.png'));
    };
    const before=plot(source,index+'-before');
    const session=createPdf2DocumentSession(file,original);
    session.apply({kind:'pdf.appendText',pageNumber:1,x:52,y:70,text:'NATIVE AST ACTION REGISTRY WITNESS',fontSize:11});
    const path=join(output,index+'-saved.pdf');
    writeFileSync(path,session.serialize());
    const reopened=parsePdfDocumentModel(readFileSync(path));
    assert.deepEqual(extractPdfActionRegistry(reopened),report);
    assert.deepEqual(readFileSync(source),original);
    assert.notDeepEqual(plot(path,index+'-reopened'),before);
    assert.match(JSON.stringify((await readPdfDocumentModel(file,reopened)).pages[0]),/NATIVE AST ACTION REGISTRY WITNESS/u);
    writeFileSync(join(output,index+'-actions.json'),JSON.stringify(report,null,2));
  }
  assert.deepEqual([...matches.keys()].sort(),Object.keys(specifications).sort());
  const by=type=>matches.get(type).action;
  assert.equal(by('GoToR').destination.pageIndex,0);
  assert.equal(by('GoToE').targets[0].name,'folio-child.pdf');
  assert.match(by('GoToDp').partRef,/^\d+:0$/u);
  assert.equal(by('Launch').file.path,'nonexistent-fixture-file.pdf');
  assert.match(by('Thread').thread.ref,/^\d+:0$/u);
  assert.match(by('Thread').bead.ref,/^\d+:0$/u);
  assert.deepEqual([by('Sound').sound.sampleRate,by('Sound').volume,by('Sound').synchronous],[8000,.5,true]);
  assert.equal(by('Movie').operation,'Pause');
  assert.equal(by('ImportData').file.path,'nonexistent-local-fixture.fdf');
  assert.equal(by('SubmitForm').file.fileSystem,'URL');
  assert.deepEqual(by('Trans').transition,{style:'Wipe',duration:.5,axis:'H',motion:'I',direction:90,scale:1,opaque:false});
  assert.equal(by('GoTo3DView').view.name,'Measured front');
  assert.deepEqual(by('RichMediaExecute').command,{name:'fixtureMeasure',argument:[true,.5,'sample']});
  assert.equal(by('SetState').appearanceState,'Shown');
});
