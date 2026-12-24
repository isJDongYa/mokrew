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
import {inspectUi} from './support/inspect-ui.mjs';
import {engine, fixtures as samples, out as output, sample, sha} from './support/runtime.mjs';

import assert from 'node:assert/strict';

import {readFileSync, writeFileSync} from 'node:fs';

import {join, resolve} from 'node:path';

const fixtureName='arlington-authored-media/pdf20-selector-and-nested-audio-slice.pdf';
const fixture=join(samples,fixtureName);
const { parsePdfDocumentModel } = await engine('document/pdfDocumentModel');
const { createPdf2DocumentSession } = await engine('editing/pdfDocumentSession');
const { snapshotPdfSpecialAnnotation, readPdfEmbeddedMediaResource } = await engine('document/pdfSpecialAnnotationStructure');

const original = sample(fixtureName);
const session = createPdf2DocumentSession(fixture, original);
assert.equal(session.apply({ kind:'pdf.setMetadata', values:{ Title:'Native media round-trip' } }).changed, true);
const nativePath = join(output, 'native-reopened-selector.pdf');
writeFileSync(nativePath, session.serialize());
assert.deepEqual(readFileSync(fixture), original);

function inspect(bytes) {
  const model = parsePdfDocumentModel(bytes);
  const page = model.getPages()[0];
  const [reference] = model.resolve(page.dict.entries.Annots);
  const specialized = snapshotPdfSpecialAnnotation(model, reference, 'Screen', page);
  const selector = specialized.renditions[0].rendition;
  const [studio, nested, fallback] = selector.options;
  assert.equal(selector.criteria.bitDepth,8);
  assert.equal(selector.preferences.bitDepth,undefined);
  assert.deepEqual(selector.preferences.languages,['en-US','zh-CN']);
  if (fixture.endsWith('pdf20-selector-overlapping-criteria.pdf')) {
    const annotation = model.resolve(reference);
    const action = model.resolve(annotation.entries.A);
    const rendition = model.resolve(action.entries.R);
    const bestEffort = model.resolve(model.resolve(rendition.entries.BE).entries.C);
    assert.equal(model.resolve(bestEffort.entries.D).entries.V,64);
  }
  const [portuguese, excerpt] = nested.options;
  assert.equal(studio.criteria.bitDepth,64);
  assert.deepEqual(studio.criteria.screenSize,[8192,4320]);
  assert.deepEqual(portuguese.preferences.languages,['pt-PT']);
  assert.equal(fallback.asset.filename,'fallback-mix.wav');
  assert.deepEqual(excerpt.range,{start:1.25,end:2.5});
  assert.equal(excerpt.asset.filename,'reference-tones.wav');
  assert.equal(excerpt.controls.volume,75);
  const resources = Object.fromEntries([fallback, excerpt].map(item => {
    const id = item.asset.playback.resourceId;
    const resource = readPdfEmbeddedMediaResource(model,id);
    assert.equal(resource.mimeType,'audio/wav');
    assert.equal(resource.bytes.readUInt32LE(24),16_000);
    assert.equal(resource.bytes.readUInt32LE(40),128_000);
    return [id,{ mime:resource.mimeType, base64:resource.bytes.toString('base64') }];
  }));
  return { annotations:[{ subtype:'Screen',pageNumber:1,specialized }],resources };
}
const before = inspect(original);
const after = inspect(readFileSync(nativePath));
assert.deepEqual(before,after);
const tests = String.raw`
import {showPdfSpecialAnnotations} from './office-pdf-catalog.js';

const wait = async predicate => {
  const end = performance.now() + 4500;
  do {
    const value = predicate();
    if (value) return value;
    await new Promise(resolve => setTimeout(resolve, 15));
  } while (performance.now() < end);
  throw new Error('Timed out waiting for playback');
};
const expect = (condition,message) => { if (!condition) throw new Error(message) };

window.run = async () => {
  const evidence = [];
  const { before,after } = proofInputs;
  for (const [phase,input] of [['source',before],['native-reopened',after]]) {
    const names = [];
    const downloads = [];
    showPdfSpecialAnnotations({ language:'pt-PT' },input.annotations, async () => {
      throw new Error('A rejected rendition requested media');
    });
    const rejected = document.querySelector('.pdf-special-annotations');
    expect(!rejected.querySelector('button[data-pdf-media-name]'),'Non-overlapping BE language criteria were ignored');
    rejected.close();
    await wait(() => !document.contains(rejected));
    showPdfSpecialAnnotations({ language:'en-US' },input.annotations, async id => {
      downloads.push(id);
      return input.resources[id];
    });
    const dialog = document.querySelector('.pdf-special-annotations');
    const options = dialog.querySelectorAll('button[data-pdf-media-name]');
    for (const button of options) names.push(button.dataset.pdfMediaName);
    expect(names.join(',') === 'reference-tones.wav', 'Selector eligibility failed: '+names.join(','));
    expect(!dialog.querySelector('audio') && downloads.length === 0,'Opening a PDF started playback');
    options[0].click();
    const audio = await wait(() => dialog.querySelector('audio')?.readyState >= 2 && dialog.querySelector('audio'));
    const loaded = await wait(() => !audio.seeking && Math.abs(audio.currentTime-1.25) < 0.03 && audio.currentTime);
    expect(audio.paused && audio.volume === 0.75 && Math.abs(audio.duration-4)<0.03,'PCM source or play settings incorrect');

    const context = new AudioContext();
    const source = context.createMediaElementSource(audio);
    const analyser = context.createAnalyser();
    const gain = context.createGain();
    analyser.fftSize = 4096;
    analyser.smoothingTimeConstant = 0;
    gain.gain.value = 0;
    source.connect(analyser).connect(gain).connect(context.destination);
    await context.resume();
    await audio.play();
    const frequencies = new Float32Array(analyser.frequencyBinCount);
    const samplePeak = () => {
      analyser.getFloatFrequencyData(frequencies);
      let peak = 0;
      for (let i=1;i<frequencies.length;i++) if (frequencies[i]>frequencies[peak]) peak=i;
      return peak*context.sampleRate/analyser.fftSize;
    };
    const measured = [];
    for (const [clock,nominal] of [[1.55,440],[2.27,660]]) {
      await wait(() => audio.currentTime>=clock);
      const peak = samplePeak();
      expect(Math.abs(peak-nominal)<18,'Unexpected tone frequency: '+peak+' vs '+nominal);
      measured.push(peak);
    }
    const stopped = await wait(() => audio.paused && Math.abs(audio.currentTime-2.5)<0.03 && audio.currentTime);
    audio.currentTime = 0.5;
    await wait(() => !audio.seeking && Math.abs(audio.currentTime-1.25)<0.03);
    await context.close();
    dialog.close();
    await wait(() => !document.contains(dialog));
    expect(downloads.length === 1,'Unselected media was loaded');
    evidence.push({phase,names,loaded,stopped,measured,seeksClamped:true,downloads:downloads.length});
  }
  return evidence;
};
`;
const evidence=await inspectUi(tests,{before,after},1000,650);
const results = { fixture, sourceSha256:sha(original), nativeSha256:sha(readFileSync(nativePath)), evidence };
writeFileSync(join(output,'verified-selector.json'),JSON.stringify(results,null,2)+'\n');
