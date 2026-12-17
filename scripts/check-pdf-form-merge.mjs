import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';

const corpus = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const output = resolve(process.argv[3] ?? 'dist/test-results/pdf-form-merge-proof');
const runtime = resolve(process.env.MOKREW_PDF_RUNTIME ?? 'dist/tree/node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const load = path => import(pathToFileURL(join(runtime,path)).href);
const destination = 'pdf-89-native-form-destination.pdf';
const source = 'comparison-89-native-form-source.pdf';
const imported = 'Intake (3).Code';

function raster(file,page) {
  return execFileSync('pdftoppm',['-r','36','-f',String(page),'-l',String(page),'-singlefile','-png',file]);
}

test('PDF-E119 merges duplicate qualified AcroForm names and keeps native widgets, font resources and action targets separate',async () => {
  const { createPdf2DocumentSession } = await load('editing/pdfDocumentSession.js');
  const { parsePdfDocumentModel } = await load('document/pdfDocumentModel.js');
  const { extractPdfAcroFormFields } = await load('document/pdfAcroformStructure.js');
  const path = file => join(corpus,file);
  const editor = createPdf2DocumentSession(destination,readFileSync(path(destination)));
  const bytes = readFileSync(path(source));
  function applyAndCheckHistory(session,edit){
    const before=session.ast(),input=session.serialize();
    session.apply(edit);
    const after=session.ast(),updated=session.serialize();
    assert.notEqual(before,after);
    assert.ok(session.undo());
    assert.equal(session.ast(),before);
    assert.deepEqual(session.serialize(),input);
    assert.ok(session.redo());
    assert.equal(session.ast(),after);
    assert.deepEqual(session.serialize(),updated);
  }
  applyAndCheckHistory(editor,{kind:'pdf.importPages',dataBase64:bytes.toString('base64')});
  mkdirSync(output,{recursive:true});
  const saved=join(output,'pdf-89-merged-independent-acroforms.pdf');
  writeFileSync(saved,editor.serialize());
  const model = parsePdfDocumentModel(readFileSync(saved));
  const fields = extractPdfAcroFormFields(model);
  const root = model.resolve(model.catalog.entries.AcroForm);
  assert.equal(model.getPages().length,2);
  assert.equal(root.entries.Fields.length,5);
  assert.deepEqual(fields.filter(field=>field.type==='Tx').map(({name,value,widgets})=>[name,value,widgets[0].pageNumber]),[
    ['Intake.Code','ORIGINAL-CODE',1],['Intake (2).Code','RESERVED-CODE',1],[imported,'IMPORT-CODE',2],
  ]);
  const originalReset=fields.find(field=>field.name==='ClearCode').widgets[0];
  const importedReset=fields.find(field=>field.name==='ClearCode (2)').widgets[0];
  assert.deepEqual(originalReset.action.fieldNames,['Intake.Code']);
  assert.deepEqual(importedReset.action.fieldNames,[imported]);
  const fontMap=model.resolve(model.resolve(root.entries.DR).entries.Font).entries;
  assert.deepEqual(Object.keys(fontMap),['F1','F1_2']);
  assert.equal(model.resolve(fontMap.F1).entries.BaseFont.value,'Helvetica');
  assert.equal(model.resolve(fontMap.F1_2).entries.BaseFont.value,'Courier');
  const importedField=fields.find(field=>field.name===imported);
  assert.match(importedField.defaultAppearance,/\/F1_2 14 Tf/u);
  assert.equal(importedField.quadding,1);
  assert.deepEqual(root.entries.CO.map(ref=>model.resolve(ref).entries.V),['ORIGINAL-CODE','RESERVED-CODE','IMPORT-CODE']);
  assert.deepEqual(raster(saved,1),raster(path(destination),1));
  assert.deepEqual(raster(saved,2),raster(path(source),1));

  const formEditor=createPdf2DocumentSession(destination,readFileSync(saved));
  applyAndCheckHistory(formEditor,{kind:'pdf.setFormFieldValue',fieldName:imported,value:'NEW-IMPORTED-VALUE'});
  const edited=join(output,'pdf-89-imported-field-edited.pdf');
  writeFileSync(edited,formEditor.serialize());
  assert.notDeepEqual(raster(edited,2),raster(saved,2));
  assert.deepEqual(raster(edited,1),raster(saved,1));
  const afterField=extractPdfAcroFormFields(parsePdfDocumentModel(readFileSync(edited))).find(field=>field.name===imported);
  assert.equal(afterField.value,'NEW-IMPORTED-VALUE');
  const resetEditor=createPdf2DocumentSession(destination,readFileSync(edited));
  applyAndCheckHistory(resetEditor,{kind:'pdf.executeFormAction',fieldName:'ClearCode (2)',widgetId:importedReset.id});
  const reset=join(output,'pdf-89-imported-action-reopened.pdf');
  writeFileSync(reset,resetEditor.serialize());
  const reopened=extractPdfAcroFormFields(parsePdfDocumentModel(readFileSync(reset)));
  assert.deepEqual(reopened.filter(field=>field.type==='Tx').map(field=>field.value),['ORIGINAL-CODE','RESERVED-CODE','IMPORT-DEFAULT']);
  assert.deepEqual(raster(reset,1),raster(saved,1));
  assert.notDeepEqual(raster(reset,2),raster(edited,2));
  assert.deepEqual(readFileSync(path(source)),bytes);
});
