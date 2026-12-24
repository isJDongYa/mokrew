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
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { copyFileSync, existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const graph = 'pptx-09-authoritative-presentation-graph.pptx';
const guided = 'pptx-10-saved-view-and-guides.pptx';
export const pptxPresentationGraphFixtures = ['regressions/parser-source/' + graph, guided];
const page = number => '.document-body .slide-surface[data-document-page="' + number + '"]:not([hidden])';
const element = (number, id) => page(number) + ' [data-slide-text-object="slide:' + id + '"]';
const print = '.office-slide-print-preview[open]';
const paper = print + ' .office-slide-print-paper[data-slide-print-layout="notes"]:not([hidden])';
const ribbon = '.document-ribbon:not([hidden])';
const replacement = 'Verified slide #257';

export async function checkPptxPresentationGraphDesktop({ activeDocument, call, evaluate, hit, host, openOffice, passed, project,
  reopenSavedOffice, resize, saveDocument, savedChecklistSamples, shot, toggleMax, ui, until, valueOf }) {
  const dispatch = (action, fields) => host.runtime.dispatch(action, fields);
  const preview = async () => dispatch('document.preview', { id: await activeDocument() });
  const current = async () => (await preview()).content.presentation;
  const apply = async command => {
    const snapshot = await preview();
    return dispatch('document.command', { id: snapshot.document.id, revision: snapshot.document.revision, command });
  };
  const shotText = async (name, selector, content) => {
    const selected = ui(selector);
    await until(() => evaluate(`(() => {
      const target = ${selected};
      if (!target?.textContent.includes(${JSON.stringify(content)})) return false;
      const range = document.createRange();
      range.selectNodeContents(target);
      const visible = [...range.getClientRects()].some(rect => {
        if (!rect.width || !rect.height) return false;
        const x = rect.left + rect.width / 2, y = rect.top + rect.height / 2;
        return y > 80 && y < innerHeight - 45 && target.contains(document.elementFromPoint(x, y));
      });
      if (!visible) target.scrollIntoView({block:'center', behavior:'instant'});
      return visible;
    })()`), 'paint visible title ' + content);
    await shot(name);
  };
  const edit = async () => {
    const enter = 'button.document-mode[aria-label="编辑"]';
    if (await evaluate(`Boolean(${ui(enter)})`)) await hit('enter native presentation editing', enter);
    await until(() => evaluate(`Boolean(${ui('button.document-mode[aria-label="只读"]:not([aria-busy])')})`),
      'finish entering native presentation editing');
  };
  const write = (fixture, artifact) => {
    if (savedChecklistSamples) copyFileSync(join(project, fixture), join(savedChecklistSamples, artifact));
  };

  async function graphState(firstTitle) {
    const deck = await current();
    assert.deepEqual(deck.slides.map(slide => slide.id), ['257', '256', '258', '259', '260']);
    assert.equal(deck.slides[2].hidden, true);
    assert.equal(deck.slides[0].partPath, 'ppt/slides/slide2.xml');
    assert.equal(deck.slides[0].notes.partPath, 'ppt/notesSlides/notesSlide2.xml');
    assert.equal(deck.slides[0].elements.find(item => item.id === '2').text, firstTitle);
    assert.deepEqual(deck.notesSize, { width: 7_772_400, height: 10_058_400 });
    assert.deepEqual(deck.sections.map(item => item.slideIds), [['257', '256', '258'], ['259', '260']]);
    assert.deepEqual(deck.customShows[0].slideIds, ['256', '259', '260']);
    assert.deepEqual(deck.showProperties.selection, { kind: 'range', start: 2, end: 4 });
    assert.equal(deck.showProperties.mode, 'browse');
    assert.equal(deck.showProperties.loop, true);
    assert.equal(deck.printProperties.colorMode, 'gray');
    await until(() => evaluate(`(() => { const bounds = ${ui(page(1))}?.getBoundingClientRect();
      return bounds?.width > 100 && Math.abs(bounds.width / bounds.height - 9700000/7200000) < .003;
    })()`), 'the page renders at the authored presentation aspect ratio');
    await until(() => evaluate(`${ui(element(1, 2))}?.textContent.trim() === ${JSON.stringify(firstTitle)}`), 'render the native first page title');
  }
  async function checkWrittenNotes(original) {
    const notes = (await current()).slides.map(({ notes }) => notes.text);
    assert.equal(notes.length, 5);
    assert.ok(notes.every(text => /^Speaker note [1-5] \/ /u.test(text) && text.endsWith(' / full text retained.')));
    const printControl = (tag, label) => print + ' ' + tag + '[aria-label=' + JSON.stringify(label) + ']';
    const color = printControl('select', '打印颜色');
    const hidden = printControl('input', '打印隐藏幻灯片');
    const openReaderPrint = () => hit('open the reader print preview', '.document-reading-controls button[aria-label="打印预览"]');
    const closePrint = () => hit('close the notes print preview', printControl('button', '关闭'));
    const normalize = text => text.replace(/\s+/gu, ' ').trim();
    const countText = (text, expected) => normalize(text).split(expected).length - 1;
    const words = text => (text.toLowerCase().match(/[\p{L}\p{N}]+/gu) ?? []).join(' ');
    const verifyNotesPages = async (positions, filter) => {
      await until(() => evaluate(`document.querySelectorAll(${JSON.stringify(paper)}).length === ${positions.length}`),
        'the authored notes pages are physically present');
      const pages = await evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(paper)}), page => ({
        source: Number(page.dataset.printSourceSlide), text: page.textContent, filter: getComputedStyle(page).filter,
        width: parseFloat(page.style.inlineSize), height: parseFloat(page.style.blockSize),
        body: Array.from(page.querySelectorAll('.slide-text-box, .office-slide-print-note-text'), block => ({
          text: block.textContent, rect: block.getBoundingClientRect().toJSON(),
          relativeTop: (block.getBoundingClientRect().top - page.getBoundingClientRect().top) / page.getBoundingClientRect().height,
        })),
      }))`);
      assert.deepEqual(pages.map(page => page.source), positions);
      for (const [index, target] of pages.entries()) {
        const expected = notes[positions[index] - 1];
        assert.equal(countText(target.text, expected), 1, 'the screen renders the notes body exactly once');
        assert.ok(Math.abs(target.width - 7_772_400/9525) < .02 && Math.abs(target.height - 10_058_400/9525) < .02);
        assert.equal(target.filter, filter);
        const note = target.body.find(block => countText(block.text, expected) === 1);
        assert.ok(note?.rect.width > 200 && note.rect.height > 25 && note.relativeTop > .48 && note.relativeTop < .8, JSON.stringify(note));
      }
      return pages;
    };
    const captureNotes = async name => {
      await evaluate(`document.querySelector(${JSON.stringify(paper)}).querySelectorAll('.slide-text-box, .office-slide-print-note-text').forEach(block => {
        if (block.textContent.includes('Speaker note 2 / Section A main')) block.scrollIntoView({block:'center',behavior:'instant'});
      })`);
      await shot(name);
    };
    const exportNotes = async (directoryName, positions, rasterized = false) => {
      const directory = join(project, directoryName);
      mkdirSync(directory);
      const pdf = join(directory, graph.replace(/\.pptx$/u, '.pdf'));
      await call('Page.setDownloadBehavior', { behavior: 'allow', downloadPath: directory });
      try {
        await hit('export the same rendered notes pages to PDF', printControl('button', '导出 PDF'));
        await until(() => existsSync(pdf), 'actual notes PDF download', 30_000);
      } finally { await call('Page.setDownloadBehavior', { behavior: 'default' }) }
      if (savedChecklistSamples) copyFileSync(pdf, join(savedChecklistSamples, 'pptx-09-' + directoryName + '.pdf'));
      const extracted = JSON.parse(execFileSync('swift', ['-e', `
import AppKit
import Foundation
import PDFKit
import Vision
let pdf = PDFDocument(url: URL(fileURLWithPath: CommandLine.arguments[1]))!
let rasterized = CommandLine.arguments[2] == "rasterized"
let pages = try (0..<pdf.pageCount).map { index -> [String: Any] in
  let page = pdf.page(at: index)!
  let box = page.bounds(for: .mediaBox)
  var output: [String: Any] = ["text": page.string ?? "", "width": box.width, "height": box.height]
  if rasterized {
    let bitmap = page.thumbnail(of: NSSize(width: 1530, height: 1980), for: .mediaBox)
    guard let pixels = bitmap.cgImage(forProposedRect: nil, context: nil, hints: nil) else { fatalError("No rendered PDF page") }
    let request = VNRecognizeTextRequest()
    request.recognitionLevel = .accurate
    request.usesLanguageCorrection = false
    try VNImageRequestHandler(cgImage: pixels).perform([request])
    output["ocr"] = (request.results ?? []).compactMap { line -> [String: Any]? in
      guard let text = line.topCandidates(1).first?.string else { return nil }
      return ["text": text, "lower": line.boundingBox.minY, "upper": line.boundingBox.maxY]
    }
  }
  return output
}
print(String(decoding: try JSONSerialization.data(withJSONObject: pages), as: UTF8.self))
`, pdf, rasterized ? 'rasterized' : 'searchable'], { encoding: 'utf8' }));
      if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples, 'pptx-09-' + directoryName + '-extraction.json'),
        JSON.stringify(extracted, null, 2) + '\n');
      assert.equal(extracted.length, positions.length);
      for (const [index, page] of extracted.entries()) {
        const expected = notes[positions[index] - 1];
        const actual = rasterized ? page.ocr.map(line => line.text).join(' ') : page.text;
        assert.equal(countText(words(actual), words(expected)), 1,
          'the exported notes body is exactly once on the corresponding PDF page: ' + JSON.stringify({ expected, actual }));
        if (rasterized) {
          const noteLine = page.ocr.find(line => words(line.text).startsWith(words(expected).split(' ').slice(0,3).join(' ')));
          assert.ok(noteLine?.lower > .22 && noteLine.upper < .49, JSON.stringify(noteLine));
        }
        assert.ok(Math.abs(page.width - 612) < 1 && Math.abs(page.height - 792) < 1, JSON.stringify(page));
      }
      return extracted;
    };

    await openReaderPrint();
    const before = await verifyNotesPages([1,2,3,4,5], 'grayscale(1)');
    await captureNotes('pptx-09-notes-exactly-once');
    await valueOf(color, 'clr');
    await verifyNotesPages([1,2,3,4,5], 'none');
    const firstPdf = await exportNotes('notes-original', [1,2,3,4,5]);
    await closePrint();
    await edit();
    await hit('open the file menu', ribbon + ' .office-file-menu');
    await hit('open the editable notes print settings', '[role=menuitem][aria-label="打印预览"]');
    await valueOf(color, 'bw');
    await hit('exclude the authored hidden slide from notes', hidden);
    await verifyNotesPages([1,2,4,5], 'grayscale(1) contrast(2)');
    await hit('commit the native print preferences', printControl('button', '保存打印设置'));
    await until(async () => {
      const settings = (await current()).printProperties;
      return settings.printWhat === 'notes' && settings.colorMode === 'bw' && settings.printHiddenSlides === false;
    }, 'the committed AST reflects the notes preferences');
    await closePrint();
    await saveDocument();
    const archive = unzipSync(readFileSync(join(project, graph)));
    assert.deepEqual(Object.keys(archive).sort(), Object.keys(original).sort());
    assert.deepEqual(Object.keys(original).filter(part => !Buffer.from(original[part]).equals(archive[part])), ['ppt/presProps.xml']);
    const properties = Buffer.from(archive['ppt/presProps.xml']).toString();
    assert.match(properties, /<p:prnPr\b(?=[^>]*prnWhat="notes")(?=[^>]*clrMode="bw")(?=[^>]*hiddenSlides="0")[^>]*\/>/u);
    await reopenSavedOffice(graph, page(1));
    await openReaderPrint();
    const reopened = await verifyNotesPages([1,2,4,5], 'grayscale(1) contrast(2)');
    const reopenedPdf = await exportNotes('notes-reopened', [1,2,4,5], true);
    await captureNotes('pptx-09-notes-preferences-reopened');
    await closePrint();
    if (savedChecklistSamples) {
      write(graph, 'pptx-09-notes-preferences-reopened.pptx');
      writeFileSync(join(savedChecklistSamples, 'pptx-09-notes-proof.json'), JSON.stringify({ before, firstPdf, reopened, reopenedPdf }, null, 2) + '\n');
    }
    passed('PPTX-R070');
    await toggleMax(false);
  }
  await resize(1536, 970);
  await openOffice(graph, page(1));
  const original = unzipSync(readFileSync(join(project, graph)));
  await graphState('Section A main');
  if (process.env.MOKREW_PPTX_GRAPH_CASE === 'notesPrint') {
    await checkWrittenNotes(original);
    return;
  }
  await hit('open the authored Notes print configuration', '.document-reading-controls button[aria-label="打印预览"]');
  await until(() => evaluate(`(() => {
    const first = ${ui(paper)};
    return first?.textContent.includes('Speaker note 2 / Section A main')
      && Math.abs(parseFloat(first.style.inlineSize) - 7772400/9525) < .01
      && Math.abs(parseFloat(first.style.blockSize) - 10058400/9525) < .01
      && getComputedStyle(first).filter === 'grayscale(1)' && document.querySelectorAll(${JSON.stringify(paper)}).length === 5;
  })()`), 'actual gray notes pages use their own authored dimensions and include the hidden slide');
  await shot('pptx-09-authored-notes-preview');
  await hit('close print preview', print + ' button[aria-label="关闭"]');
  await edit();
  await until(() => evaluate(`Array.from(document.querySelectorAll('.office-nav [data-slide-section]')).map(section => section.textContent).join(' ').includes('Field checks')`),
    'parse and render native section headings');
  await hit('open the slide show controls', ribbon + ' [role=tab][aria-label="放映"]');
  await hit('start the stored range', 'button[aria-label="从头放映"]');
  const stage = '.office-slideshow[open] .office-slideshow-stage';
  const showContains = content => until(() => evaluate(`${ui(stage)}?.textContent.includes(${JSON.stringify(content)})`), 'show paints ' + content);
  await showContains('Section A opening');
  await hit('go to the next in the authored range', '.office-slideshow[open] button[aria-label="下一页"]');
  await showContains('Section B opening');
  await hit('loop past the final shown page', '.office-slideshow[open] button[aria-label="下一页"]');
  await showContains('Section A opening');
  await shot('pptx-09-authored-show-range-and-loop');
  await hit('leave playback', '.office-slideshow[open] button[aria-label="关闭"]');
  const verifyCustomShow = async label => {
    await hit('choose an authored custom show', 'button[aria-label="放映指定方案"]');
    await hit('play the authored three-item gallery', '[role="menuitem"][aria-label="Short briefing"]');
    const gotoMember = '.office-slideshow[open] select[aria-label="跳转幻灯片"]';
    assert.deepEqual(await evaluate(`Array.from(${ui(gotoMember)}.options, option => option.text.split(' · ')[0])`), ['2', '4', '5']);
    const sequence = [[256, 'Section A opening'], [259, 'Section B opening'], [260, 'Section B final']];
    for (const [index, [id, title]] of sequence.entries()) {
      if (index) await hit('advance to the next authored custom member', '.office-slideshow[open] button[aria-label="下一页"]');
      await showContains(title);
      assert.equal(await evaluate(`${ui(stage)}?.dataset.slideId`), String(id));
    }
    await shot(label);
    await hit('leave custom playback', '.office-slideshow[open] button[aria-label="关闭"]');
  };
  await verifyCustomShow('pptx-09-authoritative-custom-show');
  await apply({ kind: 'presentation.replaceText', slideId: '257', search: 'Section A main', replacement });
  await shotText('pptx-09-current-reordered-canvas', element(1, 2), replacement);
  await saveDocument();
  const archived = unzipSync(readFileSync(join(project, graph)));
  assert.deepEqual(Object.keys(archived).filter(part => !Buffer.from(archived[part]).equals(original[part])), ['ppt/slides/slide2.xml']);
  await reopenSavedOffice(graph, page(1));
  await graphState(replacement);
  await shotText('pptx-09-reordered-graph-native-reopened', element(1, 2), replacement);
  write(graph, 'pptx-09-presentation-graph-desktop-reopened.pptx');
  await edit();
  await hit('open the custom slideshow controls after cold reopen', ribbon + ' [role=tab][aria-label="放映"]');
  await verifyCustomShow('pptx-09-authoritative-custom-show-reopened');
  passed('PPTX-P066', 'PPTX-P067', 'PPTX-P068', 'PPTX-P069', 'PPTX-P070', 'PPTX-P071', 'PPTX-P072',
    'PPTX-P073', 'PPTX-P078', 'PPTX-P079', 'PPTX-P080', 'PPTX-P102', 'PPTX-R051');
  await toggleMax(false);

  await openOffice(guided, page(1));
  const originalView = (await current()).viewProperties;
  assert.equal(originalView.lastView, 'sldSorterView');
  assert.equal(originalView.normalView.left.percentage, 21);
  assert.deepEqual(originalView.sorterViewport.scale, { x: { numerator: 3, denominator: 8 }, y: { numerator: 1, denominator: 2 } });
  assert.deepEqual(originalView.slideViewport.origin, { x: -310, y: 620 });
  const guide = direction => page(1) + ' .office-slide-guide[data-orientation="' + direction + '"]';
  const renderedGuide = (direction, coordinate, percent) => until(() => evaluate(`(() => {
    const line = ${ui(guide(direction))};
    return Math.abs(parseFloat(line?.style.${coordinate}) - ${percent}) < .0001;
  })()`), 'render ' + direction + ' guide at ' + percent + '%');
  await edit();
  await renderedGuide('vertical', 'left', 15);
  await renderedGuide('horizontal', 'top', 1_220_787.5 / 6_858_000 * 100);
  await shot('pptx-10-authored-view-guide-positions');
  const guides = [{ orientation: 'vertical', position: 2_133_600 }, originalView.guides[1]];
  await apply({ kind: 'presentation.setViewProperties', ...originalView, guides });
  await renderedGuide('vertical', 'left', 17.5);
  await saveDocument();
  await reopenSavedOffice(guided, page(1));
  assert.deepEqual((await current()).viewProperties, { ...originalView, guides });
  await edit();
  await renderedGuide('vertical', 'left', 17.5);
  await renderedGuide('horizontal', 'top', 1_220_787.5 / 6_858_000 * 100);
  await shot('pptx-10-authored-view-and-guides-reopened');
  write(guided, 'pptx-10-presentation-view-desktop-reopened.pptx');
  if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples, 'pptx-10-authored-view-proof.json'),
    JSON.stringify({ before: originalView, reopen: (await current()).viewProperties }, null, 2) + '\n');
  passed('PPTX-P074', 'PPTX-P075', 'PPTX-P076', 'PPTX-P077', 'PPTX-P081');
  await toggleMax(false);
}

export const pptxViewStateFixtures = [guided];
export async function checkPptxSavedViewDesktop(ctx) {
  const {activeDocument,evaluate,hit,host,openOffice,passed,project,reopenSavedOffice,resize,saveDocument,
    savedChecklistSamples,ui,until,valueOf} = ctx;
  const dispatch = async (action,fields={}) => host.runtime.dispatch('document.'+action,{id:await activeDocument(),...fields});
  const projection = async () => (await dispatch('preview')).content.presentation.viewProperties;
  const fromAgent = async () => (await dispatch('preview',{view:'pptx-agent-ast',selector:{scope:'overview',detail:true}}))
    .content.pptx.viewProperties;
  await resize(1740,1040);
  await openOffice(guided,page(1));
  const file=join(project,guided);
  const original=readFileSync(file);
  const source=await projection();
  await hit('edit the view sample','.document-mode[aria-label="编辑"]');
  await hit('open View',ribbon+' [role=tab][aria-label="视图"]');
  const initial=await dispatch('status');
  const notes='.slide-status-tools button[aria-label="显示讲者备注"]';
  if(!await evaluate(ui(notes)+'?.ariaPressed==="true"')) await hit('show speaker notes',notes);
  const slider='.slide-status-tools .slide-zoom-slider';
  await valueOf(slider,'137');
  await until(()=>evaluate(ui(slider)+'?.value==="137"'),'set the local zoom to 137%');
  assert.equal((await dispatch('status')).revision,initial.revision);
  assert.deepEqual(await projection(),source);
  const target=await evaluate(`(() => {
    const left=document.querySelector('.office-nav');
    const notes=document.querySelector('.office-notes');
    const body=document.querySelector('.document-body');
    return {left:Math.round(10000*left.offsetWidth/left.parentElement.clientWidth)/100,
      top:Math.round(10000*body.offsetHeight/notes.parentElement.clientHeight)/100};
  })()`);
  assert.ok(target.left>0&&target.top>0&&target.top<100);
  await hit('record this zoom and splitters',ribbon+' button[aria-label="保存当前视图"]');
  const verify=async (changed,reopened=false)=>{
    if(!reopened) await until(async ()=>(await dispatch('status')).cursor===initial.cursor+Number(changed),'view history');
    const current=await projection(),agent=await fromAgent();
    assert.deepEqual(agent.normalView,current.normalView);
    assert.deepEqual(agent.slideViewport,current.slideViewport);
    assert.deepEqual(agent.guides.items,source.guides);
    if(!changed) return assert.deepEqual(current,source);
    const scale={numerator:137,denominator:100};
    assert.deepEqual(current,{...source,slideViewport:{...source.slideViewport,scale:{x:scale,y:scale},variableScale:false},
      normalView:{...source.normalView,verticalSplitter:'restored',horizontalSplitter:'restored',
        left:{...source.normalView.left,percentage:target.left},top:{...source.normalView.top,percentage:target.top}}});
  };
  await verify(true);
  for (const [label,changed] of [['撤销',false],['重做',true]]){
    await hit(label,'.office-quick-actions button[aria-label="'+label+'"]:not(:disabled)');
    await verify(changed);
  }
  assert.deepEqual(readFileSync(file),original);
  await saveDocument();
  await reopenSavedOffice(guided,page(1));
  await verify(true,true);
  const before=unzipSync(original),after=unzipSync(readFileSync(file));
  const changed=Object.keys(after).filter(name=>!Buffer.from(after[name]).equals(before[name]));
  assert.deepEqual(changed,['ppt/viewProps.xml']);
  if(savedChecklistSamples){
    copyFileSync(file,join(savedChecklistSamples,'view.pptx'));
    writeFileSync(join(savedChecklistSamples,'view.json'),JSON.stringify({source,target,changed,final:await projection()},null,2)+'\n');
  }
  passed('PC-075 locally adjust then save current zoom and normal-view panes with native guides intact');
}
