import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const register = 'docx-48-master-register.docx';
const chapter = 'docx-48-subdocument-chapter.docx';
const frames = 'docx-48-frameset-register.docx';
const attachments = 'docx-48-attachment-register.docx';
const scoped = 'docx-48-schema-scope.docx';
const invalid = 'docx-48-schema-invalid.docx';
const damaged = 'docx-48-damaged-import.docx';
const strict = 'docx-37-canal-service-notice-strict.docx';
const paper = '.document-body .office-page[data-document-page="1"]';
const wordEditor = '.document-ribbon:not([hidden])';
const fileMenu = '.office-file-menu';
const schemaDialog = '.word-schema-dialog[open]';
const savedText = 'A48 gate inspection was recorded after the final measurement.';
const oledPreview = paper + ' [data-word-embedded-object="archive-capsule-preview"] img[src]';

export const wordAuxiliaryFixtures = [register, chapter, frames, attachments, scoped, invalid, damaged, strict];

export async function checkDocxAuxiliary(context) {
  const { openOffice, reopenSavedOffice, saveDocument, hit, click, valueOf, until, evaluate, shot,
    toggleMax, project, savedChecklistSamples, ui, passed, mediaFixture, waitForForm } = context;
  const original = name => join(mediaFixture, '__echoink_document_fixtures__', 'docx', name);
  const entry = name => join(project, name);
  const readZip = path => unzipSync(readFileSync(path));
  const wordFile = join(mediaFixture, 'files', 'sample5.doc');
  const contains = (selector, ...labels) => until(() => evaluate(JSON.stringify(labels) + '.every(label => ' + ui(selector)
    + '?.innerText.includes(label))'), labels.join(', ') + ' are painted');
  const visible = (...labels) => contains(paper, ...labels);
  const property = (...words) => until(() => evaluate('Array.from(document.querySelectorAll(".office-properties .office-property")).some(row => '
    + JSON.stringify(words) + '.every(word => row.innerText.includes(word)))'), 'display properties ' + words.join(', '));
  const edit = async () => {
    const editorVisible = () => evaluate('Boolean(' + ui(wordEditor) + ')');
    if (!(await editorVisible())) await hit('switch Word to edit mode', 'button.document-mode[aria-label="编辑"]');
    await until(editorVisible, 'display the Word editor ribbon');
  };
  const showProperties = async () => {
    await edit();
    await click(fileMenu);
    await hit('open Word document properties', '[role=menuitem][aria-label="文档属性"]');
  };
  const openValidation = async () => {
    await edit();
    await click(fileMenu);
    await hit('validate the Word document schema', '[role=menuitem][aria-label="验证 XML 模式"]');
  };
  const closeValidation = () => click(schemaDialog + ' button[aria-label="关闭"]');
  const appendAndReopen = async name => {
    await edit();
    await hit('open the Word Insert ribbon', '[role=tab][aria-label="插入"]');
    await hit('append a Word source paragraph', '.document-ribbon button[aria-label="插入段落"]');
    await until(() => evaluate('Boolean(' + ui('.form-popover textarea') + ')'), 'show new paragraph form');
    await valueOf('.form-popover textarea', savedText);
    await click('.form-popover button[type=submit]');
    await waitForForm();
    if (name === damaged) {
      const before = readFileSync(entry(name));
      const id = await context.activeDocument();
      await assert.rejects(context.host.runtime.dispatch('document.save',{ id }),
        {code:'docx-recovery-copy-required',action:'save-as'});
      assert.deepEqual(readFileSync(entry(name)),before);
      await hit('save a recovered DOCX separately','.office-quick-actions button[aria-label="保存"]');
      const picker='.path-picker[open]', accept=picker+' .path-picker-accept:not(:disabled)';
      await until(()=>evaluate('Boolean('+ui(accept)+')'),'show the recovery copy destination');
      const copy=name.replace(/\.docx$/u,'-recovered.docx');
      assert.equal(await evaluate(ui(picker+' .path-picker-details input')+'?.value'),copy);
      await shot('docx-recovery-copy-destination');
      await click(accept);
      await until(async()=> (await context.host.runtime.dispatch('document.status',{id})).name===copy,
        'switch the current tab to the retained copy');
      assert.deepEqual(readFileSync(entry(name)),before);
      name=copy;
    } else await saveDocument();
    await reopenSavedOffice(name, paper);
    await visible(savedText);
    if (savedChecklistSamples) {
      mkdirSync(savedChecklistSamples, { recursive:true });
      copyFileSync(entry(name), join(savedChecklistSamples, 'desktop-' + name));
    }
  };
  const preserved = (name, paths) => {
    const before = readZip(original(name));
    const after = readZip(entry(name===damaged?name.replace(/\.docx$/u,'-recovered.docx'):name));
    for (const path of paths) assert.deepEqual(after[path], before[path], path);
    return after;
  };
  const paintOle = async () => {
    await until(() => evaluate('(() => {const img = ' + ui(oledPreview)
      + '; return Boolean(img && img.naturalWidth > 0 && img.naturalHeight > 0 && img.getBoundingClientRect().width > 100);})()'),
    'paint the authored opaque Word object preview');
    assert.equal(await evaluate(ui(oledPreview) + '.alt'), 'Archive capsule verification scan');
  };

  await openOffice(chapter, paper);
  await visible('Downstream Lift Gate Procedure');
  await toggleMax(false);

  await openOffice(register, paper);
  await visible('Master Canal Maintenance Register', 'Procedure below refers to the downstream lift gate.');
  await showProperties();
  await property('子文档', chapter, 'rGateChapter');
  await property('缺失外部关系', 'rUnlistedChapter', 'word/_rels/document.xml.rels', 'word/document.xml');
  await property('附加特性', 'InspectionPrecision ≥ 0.1', 'urn:canal:inspection');
  await appendAndReopen(register);
  await visible('Master Canal Maintenance Register');
  await showProperties();
  await property('子文档', chapter);
  await property('附加特性', 'RegistryRevision = A48');
  const reopenedRegister = preserved(register, ['word/_rels/document.xml.rels', 'customXml/gate-characteristics.xml']);
  assert.match(Buffer.from(reopenedRegister['word/document.xml']).toString(), /w:subDoc r:id="rGateChapter"/u);
  await shot('checklist-docx-48-master-relationships');
  passed('DOCX-P074', 'DOCX-P075', 'DOCX-P080', 'DOCX-V017');
  await toggleMax(false);

  await openOffice(frames, paper);
  await visible('Legacy Lock Station Frames');
  await appendAndReopen(frames);
  await showProperties();
  await property('框架集', 'Lift gate handover', '按行排列');
  await property('框架集', 'Relief team', '按列排列');
  await property('框架', 'Operation log', chapter, 'rFrameLog');
  await property('缺失外部关系', 'rFrameArchiveMissing', 'word/_rels/webSettings.xml.rels');
  preserved(frames, ['word/webSettings.xml', 'word/_rels/webSettings.xml.rels']);
  await shot('checklist-docx-48-nested-frames');
  passed('DOCX-P076');
  await toggleMax(false);

  await openOffice(attachments, paper);
  await visible('Gate Instrument Package References');
  await paintOle();
  await appendAndReopen(attachments);
  await paintOle();
  await showProperties();
  await property('嵌入包', 'word/embeddings/river-reading.xlsx', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  await property('外链对象', 'https://example.org/river/reading.xlsx', '按扩展名推断', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  await property('嵌入对象', 'word/embeddings/archive-report.bin', 'application/vnd.openxmlformats-officedocument.oleObject');
  const embedded = preserved(attachments, ['word/embeddings/river-reading.xlsx', 'word/embeddings/archive-report.bin',
    'word/media/image1.png', 'word/_rels/document.xml.rels']);
  assert.deepEqual(Buffer.from(embedded['word/embeddings/archive-report.bin']), readFileSync(wordFile));
  await shot('checklist-docx-48-embedded-object');
  passed('DOCX-P082', 'DOCX-V020');
  await openValidation();
  await contains(schemaDialog + ' [role=status]', 'Transitional', '模式验证通过');
  await closeValidation();
  passed('DOCX-V008');
  await toggleMax(false);

  await openOffice(scoped, paper);
  await visible('Namespace Compatibility Inspection', 'Current document branch retained.');
  assert.doesNotMatch(await evaluate(ui(paper) + '.innerText'), /Archive-only extension|Office of the future/u);
  await appendAndReopen(scoped);
  await openValidation();
  await contains(schemaDialog + ' [role=status]', 'Transitional', '模式验证通过');
  const body = Buffer.from(readZip(entry(scoped))['word/document.xml']).toString();
  assert.match(body, /mc:AlternateContent/u);
  assert.match(body, /A48-retain-on-save/u);
  await shot('checklist-docx-48-mce-validation');
  await closeValidation();
  await toggleMax(false);

  await openOffice(invalid, paper);
  await visible('Register With Property Error');
  await openValidation();
  await contains(schemaDialog + ' [role=status]', '1 个部件有错误');
  await contains(schemaDialog + ' .word-schema-issues', 'word/document.xml', 'authored-invalid-alignment-a48');
  await shot('checklist-docx-48-invalid-schema-location');
  await closeValidation();
  passed('DOCX-P063');
  await toggleMax(false);

  await openOffice(strict, paper);
  await visible('Canal Service Notice');
  await appendAndReopen(strict);
  await openValidation();
  await contains(schemaDialog + ' [role=status]', 'Strict', '模式验证通过');
  await shot('checklist-docx-48-strict-validation');
  await closeValidation();
  await toggleMax(false);
  passed('DOCX-V007');

  await openOffice(damaged, paper);
  const retained = paper + ' [data-word-alt-chunk-state=source-retained]';
  const corruptPart = 'word/import/a48-damaged-receipt.xml';
  await visible('Fuel Lock Import Recovery', 'Operations continued in the rest of the document.');
  await contains(retained, '导入内容损坏，已保留原始部件', corruptPart);
  await appendAndReopen(damaged);
  await contains(retained, corruptPart);
  await visible('Operations continued in the rest of the document.');
  preserved(damaged, [corruptPart, 'word/_rels/document.xml.rels', 'word/numbering.xml']);
  await shot('checklist-docx-48-retained-import');
  await toggleMax(false);
  passed('DOCX-V019');
}
