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
import {engine, fixtures, out as output, sample} from './support/runtime.mjs';
import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {readFileSync, writeFileSync} from 'node:fs';
import {join, resolve} from 'node:path';

import {test} from 'node:test';

const name='pdf-77-calibrated-rectilinear-measurement.pdf';
const close=(a,b)=>assert.ok(Math.abs(a-b)<.000000001,`${a} is not ${b}`);

test('PDF-P256 reads rectilinear viewport and annotation scales, compound units and axis equivalence before and after native edit',async()=>{
  const {parsePdfDocumentModel}=await engine('document/pdfDocumentModel');
  const {readPdfDocumentModel}=await engine('pdfEngine');
  const {createPdf2DocumentSession}=await engine('editing/pdfDocumentSession');
  const path=join(fixtures,name);
  const original=sample(name);
  const model=parsePdfDocumentModel(original);
  const before=await readPdfDocumentModel(name,model);
  const [metric,other]=before.pages;
  const [line,area]=metric.annotations;
  const [fractions,incomparable]=other.annotations;
  assert.equal(metric.measurements[0].label,'Survey coordinates');
  assert.deepEqual(metric.measurements[0].box,[43,130,570,630]);
  assert.deepEqual(metric.measurements[0].calibration,line.measurementScale);
  assert.deepEqual(area.measurementScale,line.measurementScale);
  const calibration=line.measurementScale;
  assert.equal(calibration.ratio,'X 1 pt = 0.05 m, Y 1 pt = 2 cm');
  assert.deepEqual(calibration.origin,[50,50]);
  assert.equal(calibration.verticalToHorizontal,.01);
  assert.deepEqual(calibration.units.horizontal.map(unit=>[unit.unit,unit.factor]),[['m',.05],['cm',100]]);
  assert.deepEqual(calibration.units.vertical.map(unit=>[unit.unit,unit.factor]),[['cm',2]]);
  assert.equal(calibration.units.angle[0].fractionMode,'R');
  assert.equal(calibration.units.slope[0].unit,'ratio');
  assert.equal(calibration.units.distance[1].keepUnits,true);
  close(line.measurement.value,3.4);
  assert.equal(line.measurement.formatted,'3 m 40.00 cm');
  close(area.measurement.value,14.4);
  assert.equal(area.measurement.unit,'m^2');
  assert.equal(fractions.measurement.formatted,'1 ft 4 7/8 in');
  assert.equal(fractions.measurementScale.units.distance[1].precision,16);
  assert.equal(incomparable.measurementScale.units.vertical[0].unit,'degC');
  assert.equal(incomparable.measurement,undefined);

  const editor=createPdf2DocumentSession(name,original);
  editor.apply({kind:'pdf.updateShapeAnnotation',shapeType:'Line',pageNumber:1,annotationId:line.id,geometry:[100,460,180,460],
    width:4,color:[.15,.52,.27]});

  const pathSaved=join(output,'native-measurement-reopened.pdf');
  writeFileSync(pathSaved,editor.serialize());
  const afterModel=parsePdfDocumentModel(readFileSync(pathSaved));
  const annotation=(doc,index)=>doc.resolve(doc.resolve(doc.getPages()[0].dict.entries.Annots)[index]);
  assert.deepEqual(annotation(afterModel,0).entries.Measure,annotation(model,0).entries.Measure);
  assert.deepEqual(afterModel.resolve(annotation(afterModel,0).entries.Measure),model.resolve(annotation(model,0).entries.Measure));
  assert.deepEqual(afterModel.resolve(annotation(afterModel,0).entries.L),[100,460,180,460]);
  const current=await readPdfDocumentModel(name,afterModel);
  assert.equal(current.pages[0].annotations[0].measurement.formatted,'4 m');
  assert.deepEqual(current.pages[0].measurements,metric.measurements);
  const ap=afterModel.resolve(afterModel.resolve(annotation(afterModel,0).entries.AP).entries.N);
  assert.match(ap.data.toString('latin1'),/\(4 m\) Tj/u);
  assert.deepEqual(current.pages[1].measurements,other.measurements);
  for(const [doc,stem] of [[path,'original'],[pathSaved,'edited']]) execFileSync('pdftoppm',['-r','72','-png',doc,join(output,stem)]);
  assert.notDeepEqual(readFileSync(join(output,'edited-1.png')),readFileSync(join(output,'original-1.png')));
  assert.deepEqual(readFileSync(join(output,'edited-2.png')),readFileSync(join(output,'original-2.png')));
  assert.deepEqual(readFileSync(path),original);
});
