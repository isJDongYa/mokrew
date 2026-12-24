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
import { installed } from './document-check.mjs';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { localDocxDriver } from './check-docx-visual-desktop.mjs';
import { probe } from './check-docx-page-geometry-desktop.mjs';
import { copyFileSync, existsSync, mkdirSync, readFileSync, readdirSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { unzipSync } from 'fflate';

const base = 'docx-41-package-ledger.docx';
const signed = 'docx-41-signed-ledger.docx';
const interleaved = 'docx-41-interleaved-ledger.docx';
const aliases = 'docx-41-uri-ledger.docx';
const strict = 'docx-37-canal-service-notice-strict.docx';
const unknown = 'docx-36-north-weir-package-ledger.docx';
const standard = 'docx-41-standard-password.docx';
const agile = 'docx-41-agile-password.docx';
const incorrectExtension = 'docx-41-relabelled-package.docm';
const legacy = 'docx-41-legacy-identity.docx';
const invalidCrc = 'docx-41-invalid-document-crc.docx';
const templates = ['docm', 'dotx', 'dotm'].map(extension => 'docx-41-identity.' + extension);
const initialPassword = 'Registry-A41-Only';
const copyPassword = 'Opened only by custody desk A41';
const protectedCopy = 'docx-41-package-ledger-protected.docx';
const paper = '.document-body .office-page[data-document-page="1"]';
const pictures = paper + ' img[src]';
const editButton = 'button.document-mode[aria-label="编辑"]';
const fileMenu = '.office-file-menu';
const unlock = '.word-unlock-dialog[open]';
const passwordEntry = unlock + ' input[aria-label="打开密码"]';
const mutation = 'Custody confirmed at downstream desk A41.';

export const packageFixtures = [base, signed, interleaved, aliases, strict, unknown, standard, agile, incorrectExtension,
  legacy, invalidCrc, ...templates];

export const macroNameFixtures = [templates[0]];
export const checkMacroName = context => checkDocxPackage(context, true);

export async function checkDocxPackage(context, macroName = false) {
  const { openOffice, activeDocument, reopenSavedOffice, saveDocument, evaluate, until, shot, passed,
    hit, click, valueOf, toggleMax, project, savedChecklistSamples, host, ui, mediaFixture, waitForForm, readable } = context;

  const paragraphFor = phrase => "Array.from(document.querySelectorAll('.document-body .office-page p[data-paragraph]')).find(node => node.textContent.startsWith(" + JSON.stringify(phrase) + '))';
  const visibleText = (phrase, scope = paper) => until(() => evaluate(
    'Boolean(' + ui(scope) + '?.innerText.includes(' + JSON.stringify(phrase) + '))'), 'paint Word text ' + phrase);
  const paintedImages = count => until(() => evaluate('Array.from(document.querySelectorAll(' + JSON.stringify(pictures) + ')).filter(img => img.naturalWidth > 0 && img.getBoundingClientRect().width > 0).length === ' + count), 'paint ' + count + ' local Word pictures');
  const edit = async () => {
    const ribbon = () => evaluate('Boolean(' + ui('.document-ribbon:not([hidden])') + ')');
    if (!(await ribbon())) await hit('switch to Word editor', editButton);
    await until(ribbon, 'render the Word ribbon');
  };
  const savingCopy = (name, evidence = name) => {
    if (!savedChecklistSamples) return;
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(join(project, name), join(savedChecklistSamples, evidence));
  };
  const packageDetails = async (...values) => {
    await click(fileMenu);
    await hit('open document package properties', '[role=menuitem][aria-label="文档属性"]');
    await until(() => evaluate(JSON.stringify(values) + ".every(value => Array.from(document.querySelectorAll('.office-property')).some(row => row.innerText.includes(value)))"), 'display package details ' + values.join(', '));
  };
  const chooseParagraph = (phrase, from = 0, to = 7) => until(() => evaluate('(() => {'
    + 'const p = ' + paragraphFor(phrase) + '; if (!p) return false;'
    + 'const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);'
    + 'let a, b, source, offset = 0; while ((source = walker.nextNode())) {'
    + 'const next = offset + source.length;'
    + 'if (!a && next > ' + from + ') a = [source, ' + from + ' - offset];'
    + 'if (next >= ' + to + ') { b = [source, ' + to + ' - offset]; break } offset = next; }'
    + 'if (!a || !b) return false;'
    + 'const range = document.createRange(); range.setStart(...a); range.setEnd(...b);'
    + 'const selection = getSelection(); selection.removeAllRanges(); selection.addRange(range);'
    + 'p.dispatchEvent(new PointerEvent("pointerup", { bubbles: true }));'
    + 'return p.classList.contains("office-active-object"); })()'), 'select the native Word text ' + phrase);
  const bold = async (phrase, name, from = 0, to = 7, formatted = phrase.slice(from, to), persist = saveDocument) => {
    await edit();
    await hit('open the Word Home ribbon', '[role=tab][aria-label="开始"]');
    await chooseParagraph(phrase, from, to);
    await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');
    await hit('format the selected source run', '.document-ribbon button[aria-label^="加粗"]:not(:disabled)');
    await persist();
    await reopenSavedOffice(name, paper);
    await until(() => evaluate('(() => {const paragraph = ' + paragraphFor(phrase)
      + '; return Boolean(paragraph && Array.from(paragraph.children).some(run => run.textContent.includes('
      + JSON.stringify(formatted) + ') && getComputedStyle(run).fontWeight === "700"));})()'), 'paint the saved bold run ' + name);
  };
  const append = async phrase => {
    await hit('open Word Insert tools', '[role=tab][aria-label="插入"]');
    await hit('insert a native Word paragraph', '.document-ribbon button[aria-label="插入段落"]');
    await until(() => evaluate('Boolean(' + ui('.form-popover textarea') + ')'), 'open the native paragraph form');
    await valueOf('.form-popover textarea', phrase);
    await click('.form-popover button[type=submit]');
    await waitForForm();
  };
  const encryptedOpen = async (name, password, wrong, alreadyMaximized = false, refused) => {
    if (!alreadyMaximized) await hit('open encrypted Word file ' + name, '.file-row[aria-label=' + JSON.stringify(name) + ']');
    await until(() => evaluate('Boolean(' + ui(unlock) + ')'), 'request the Word password');
    const submit = async value => {
      await valueOf(passwordEntry, value);
      await click(unlock + ' button[aria-label="解锁"]');
    };
    if (wrong) {
      await submit('wrong password');
      await visibleText('密码不正确', unlock + ' [role=status]');
      if (process.env.MOKREW_DOCX_UNLOCK_CASE==='pair') assert.equal(host.runtime.tree.startById('mokrew.document.docx').live.size,0);
      assert.equal(await evaluate('Boolean(' + ui('.tab[data-active=true] button[aria-label=' + JSON.stringify(name) + ']') + ')'), false);
    }
    if (wrong) refused?.();
    await submit(password);
    await until(() => evaluate('!' + ui(unlock) + ' && Boolean(' + ui('.tab[data-active=true] button[aria-label=' + JSON.stringify(name) + ']') + ' && ' + ui(paper) + ')'), 'open Word with the supplied password');
    if (!alreadyMaximized) await toggleMax(true);
    await visibleText('Package Custody Register');
    await paintedImages(1);
  };
  const close = async name => {
    const id = await activeDocument();
    const title = '.tab button.title[aria-label=' + JSON.stringify(name) + ']';
    await toggleMax(false);
    await hit('close the Word evidence file', title + ' ~ .tab-close');
    await until(() => evaluate('!' + ui(title)), 'close ' + name);
    await host.runtime.dispatch('document.discard', { id });
  };

  async function correctExtension(sourceName, extension) {
    await openOffice(sourceName, paper);
    await visibleText('Package Custody Register');
    await edit();
    const macro = extension === '.docm';
    const type = macro ? 'application/vnd.ms-word.document.macroEnabled.main+xml' : 'wordprocessingml.document.main+xml';
    const vba = 'word/vbaProject.bin';
    const checkIdentity = async mismatch => {
      const id = await activeDocument();
      const {wordPackage:pkg} = (await host.runtime.dispatch('document.preview',{id})).content;
      assert.deepEqual([pkg.identity, pkg.expectedExtension, pkg.extensionMismatch, pkg.contentType, pkg.macros],
        ['macroDocument', extension, mismatch, type, [vba]]);
    };
    if (macro) await checkIdentity(true);
    await packageDetails('实际类型应使用的扩展名', extension, ...(macro ? ['启用宏的 Word 文档', vba] : []));
    const correctName = sourceName.replace(/\.doc[xm]$/u, extension);
    const wrongPath = join(project, sourceName), correctPath = join(project, correctName);
    const beforeSave = readFileSync(wrongPath);
    await bold('Registry witness', correctName, 0, 7, 'Registr', async () => {
      const id = await activeDocument();
      const status = () => host.runtime.dispatch('document.status', {id});
      const draft = await status();
      assert.ok(draft.dirty);
      const picker = '.path-picker[open]';
      for (const cancel of [true, false]) {
        await click('.office-quick-actions button[aria-label="保存"]');
        const accept = picker + ' .path-picker-accept:not(:disabled)';
        await until(() => evaluate('Boolean(' + ui(accept) + ')'), 'show correct Word destination');
        assert.equal(await evaluate(ui(picker + ' .path-picker-details input') + '.value'), correctName);
        assert.equal(existsSync(correctPath), false);
        if (cancel) await shot(macro ? 'macro-name-cancel' : 'docx-41-correct-extension');
        await click(cancel ? picker + ' [aria-label="取消"]' : accept);
        await until(() => evaluate('!' + ui(picker)), 'close corrected Word destination');
        assert.deepEqual(readFileSync(wrongPath), beforeSave);
        if (cancel) {
          const current = await status();
          assert.ok(current.dirty);
          assert.equal(current.revision, draft.revision);
          assert.equal(current.path, wrongPath);
          assert.equal(existsSync(correctPath), false);
        }
      }
      await until(async () => (await status()).path === correctPath && !(await status()).dirty, 'save corrected copy');
      const files = unzipSync(readFileSync(correctPath));
      assert.ok(Buffer.from(files['[Content_Types].xml']).toString().includes(type));
      assert.deepEqual(files['word/media/image1.png'], unzipSync(beforeSave)['word/media/image1.png']);
    });
    savingCopy(correctName);
    if (macro) {
      await checkIdentity(false);
      assert.deepEqual(readFileSync(wrongPath), beforeSave);
      const saved = readFileSync(correctPath), files = unzipSync(saved), original = unzipSync(beforeSave);
      const hash = value => createHash('sha256').update(value).digest('hex');
      const links = 'word/_rels/document.xml.rels';
      assert.deepEqual(Object.keys(files).sort(), Object.keys(original).sort());
      assert.deepEqual(Object.keys(files).filter(k => hash(files[k]) !== hash(original[k])), ['word/document.xml']);
      assert.match(Buffer.from(files[links]).toString(), /<Relationship [^>]*\/vbaProject"[^>]*Target="vbaProject\.bin"/u);
      const test = probe(context, correctName);
      const line = await test.read({scope:'paragraph', id:'word:para:E0000005'});
      assert.equal(line.text, 'Registry witness: measured depth 42 metres.');
      assert.ok(line.runs.some(r => r.text.includes('Registr') && r.bold));
      test.report('macro-name', { sourceName, correctName, input:hash(beforeSave), output:hash(saved),
        macro:hash(files[vba]), relationships:hash(files[links]), contentTypes:hash(files['[Content_Types].xml']), text:line.text });
    }
    await shot(macro ? 'macro-name-reopened' : 'docx-41-corrected-reopened');
  }

  if (macroName) {
    const name = 'docx-41-macro-alias.docx';
    const original = join(project, macroNameFixtures[0]);
    const input = readFileSync(original);
    assert.ok(createHash('sha256').update(input).digest('hex').startsWith('beb8f1737d1a'));
    copyFileSync(original, join(project, name));
    await evaluate('document.querySelector("[aria-label=文件工作区]").dispatchEvent(new Event("change",{bubbles:true}))');
    await correctExtension(name, '.docm');
    assert.deepEqual(readFileSync(original), input);
    passed('DOCX macro document under a DOCX suffix');
    return;
  }

  if (process.env.MOKREW_DOCX_UNLOCK_CASE==='pair') {
    const summarize=bytes=>createHash('sha256').update(bytes).digest('hex');
    const provider=host.runtime.tree.startById('mokrew.document.docx');
    const {inspectDocxContainer}=await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
    const scans=()=>{
      const files=new Map();
      for(const entry of readdirSync(dirname(project),{recursive:true,withFileTypes:true})) {
        if(!entry.isFile() || entry.parentPath.startsWith(project))continue;
        const absolute=join(entry.parentPath,entry.name);
        let bytes;
        try {bytes=readFileSync(absolute)}catch (error){if(error.code==='ENOENT')continue;throw error}
        const patterns=[initialPassword,'wrong password','Package Custody Register',mutation];
        files.set(absolute,{digest:summarize(bytes),zip:bytes.subarray(0,4).toString('hex')==='504b0304',
          clear:patterns.some(value=>['utf8','utf16le'].some(encoding=>bytes.includes(Buffer.from(value,encoding))))});
      }
      return files;
    };
    const evidence=[],driver=localDocxDriver(context);
    for(const name of [standard,agile]){
      const path=join(project,name),original=readFileSync(path),test=probe(context,name);
      const record=(step,fields={})=>{
        evidence.push({name,step,digest:summarize(readFileSync(path)),sessions:provider.live.size,...fields});
        test.report('open-protection',evidence);
      };
      const prior=scans();
      const rejected=step=>{
        assert.equal(provider.live.size,0);
        assert.equal(summarize(readFileSync(path)),summarize(original));
        const changed=[...scans()].filter(([file,value])=>prior.get(file)?.digest!==value.digest);
        const matches=changed.filter(([,item])=>item.clear||item.zip);
        record(step,{container:inspectDocxContainer(original),scanned:changed.length,clearOrPackage:matches.length});
        assert.equal(matches.length,0);
      };
      await hit('Open a protected fixture','.file-row[aria-label='+JSON.stringify(name)+']');
      await until(()=>evaluate('Boolean('+ui(unlock)+')'),'unlock dialog');
      await click(unlock+' button[aria-label="关闭"]');
      await until(()=>evaluate('!'+ui(unlock)),'cancel protected open');
      assert.equal(provider.live.size,0);
      assert.equal(summarize(readFileSync(path)),summarize(original));
      rejected('cancelled');
      await encryptedOpen(name,initialPassword,true,false,()=>rejected('refused'));
      await edit();
      const protectedState=async step=>{
        const id=await activeDocument(),native=provider.get(id).native;
        const {revision,dirty,cursor}=await host.runtime.dispatch('document.status',{id});
        assert.equal(native.encrypted(),true);
        assert.throws(()=>native.serialize(),/encrypted/u);
        record(step,{revision,dirty,cursor,encrypted:native.encrypted(),plaintextExportDenied:true});
      };
      await protectedState('wrong-refused-then-open');
      await append(mutation);
      const value=async()=>(await test.read({scope:'search',query:mutation})).items;
      await until(async()=>(await value()).length===1,'unsaved marker');
      const hitRow=(await value())[0];
      assert.equal(summarize(readFileSync(path)),summarize(original));
      await protectedState('manual');
      const editSuffix=()=>test.edit({kind:'word.editTextSelection',paragraphId:hitRow.paragraphId,
        startOffset:hitRow.endOffset,endOffset:hitRow.endOffset,text:'X'});
      await editSuffix();
      const suffix=async()=>(await test.read({scope:'search',query:mutation+'X'})).items;
      await until(async()=>(await suffix()).length===1,'agent suffix');
      await protectedState('agent');
      await until(()=>evaluate('document.querySelector(' + JSON.stringify('.document-body') + ').innerText.includes(' +JSON.stringify(mutation+'X')+')'),'paint suffix');
      await driver.history('撤销');
      await until(async()=>(await suffix()).length===0,'undo suffix');
      await protectedState('undo');
      await driver.history('重做');
      await until(async()=>(await suffix()).length===1,'redo suffix');
      await protectedState('redo');
      await saveDocument();
      const saved=readFileSync(path);
      assert.equal(saved.subarray(0,8).toString('hex'),'d0cf11e0a1b11ae1');
      assert.equal(saved.includes(Buffer.from(mutation)),false);
      record('saved',{container:inspectDocxContainer(saved)});
      savingCopy(name);
      await close(name);
      await encryptedOpen(name,initialPassword,true);
      assert.equal((await suffix()).length,1);
      await protectedState('cold');
      await shot('encrypted-reopened-'+(name===standard?'first':'second'));
      await edit();
      await editSuffix();
      await until(async()=>(await test.read({scope:'search',query:mutation+'XX'})).items.length===1,'continue');
      await protectedState('continued');
      await driver.history('撤销');
      await until(async()=>(await suffix()).length===1,'restore');
      await close(name);
    }
    passed('DOCX-07-DQ-06');
    return;
  }

  await openOffice(signed, paper);
  await visibleText('Package Custody Register');
  await paintedImages(1);
  await edit();
  await packageDetails('2026-01-19T12:40:09+02:00', '证书未验证');
  await click(fileMenu);
  const signedState = '[role=menuitem][aria-label^="原始签名"]';
  await visibleText('签名完整性通过，证书未验证', signedState);
  await shot('checklist-docx-41-signature-before-save');
  await hit('save the original signed package', '[role=menuitem][aria-label="保存"]');
  assert.deepEqual(readFileSync(join(project, signed)), readFileSync(join(mediaFixture, '__echoink_document_fixtures__', 'docx', signed)));
  await reopenSavedOffice(signed, paper);
  await visibleText('Package Custody Register');
  await paintedImages(1);
  savingCopy(signed);
  passed('DOCX-P023', 'DOCX-P044', 'DOCX-P045', 'DOCX-P046', 'DOCX-P047', 'DOCX-P048', 'DOCX-P049', 'DOCX-P050', 'DOCX-P057', 'DOCX-E266', 'DOCX-V009');
  await toggleMax(false);

  await openOffice(interleaved, paper);
  await visibleText('Registry witness: measured depth 42 metres.');
  await paintedImages(1);
  await bold('Registry witness', interleaved);
  const matter = unzipSync(readFileSync(join(project, interleaved)));
  assert.ok(matter['word/document.xml'] && matter['[Content_Types].xml']);
  assert.ok(Object.keys(matter).every(part => !part.endsWith('.piece')));
  savingCopy(interleaved);
  await shot('checklist-docx-41-interleaved-reopened');
  passed('DOCX-P039', 'DOCX-P040');
  await toggleMax(false);

  await openOffice(aliases, paper);
  await visibleText('Package Custody Register');
  await paintedImages(1);
  await bold('Registry witness', aliases);
  await edit();
  await packageDetails('外部关系的 URI 无效', '%Q0');
  savingCopy(aliases);
  passed('DOCX-P053', 'DOCX-P055');
  await toggleMax(false);

  for (const [index, name] of templates.entries()) {
    await openOffice(name, paper);
    await visibleText('Package Custody Register');
    await paintedImages(1);
    await bold('Registry witness', name);
    await edit();
    const expectedIdentity = ['启用宏的 Word 文档', 'Word 模板', '启用宏的 Word 模板'][index];
    await packageDetails(...(index === 0 ? [expectedIdentity, 'word/vbaProject.bin'] : [expectedIdentity]));
    savingCopy(name);
    await toggleMax(false);
  }
  passed('DOCX-P003', 'DOCX-E268');

  await encryptedOpen(standard, initialPassword, true);
  await edit();
  await append(mutation);
  await saveDocument();
  assert.equal(readFileSync(join(project, standard)).subarray(0, 8).toString('hex'), 'd0cf11e0a1b11ae1');
  await close(standard);
  await encryptedOpen(standard, initialPassword);
  await visibleText(mutation);
  savingCopy(standard);
  await shot('checklist-docx-41-standard-encrypted-save-reopened');
  await toggleMax(false);
  await encryptedOpen(agile, initialPassword);
  await toggleMax(false);
  passed('DOCX-P024', 'DOCX-P025', 'DOCX-V018');

  await openOffice(base, paper);
  await edit();
  await append(mutation);
  await saveDocument();
  await click(fileMenu);
  await hit('expand document encryption', '.word-file-expand[aria-label="文档加密的更多选项"]');
  await hit('apply password to a Word copy', '.word-file-submenu [role=menuitem][aria-label="密码加密"]');
  const protect = '.word-protection-dialog[open]';
  const newPassword = protect + ' input[aria-label="新打开密码"]';
  await until(() => evaluate('Boolean(' + ui(newPassword) + ')'), 'show the Word password choice');
  await valueOf(newPassword, copyPassword);
  await valueOf(protect + ' input[aria-label="重复打开密码"]', copyPassword);
  await click(protect + ' button[aria-label="保存受保护副本"]');
  const confirm = '.path-picker[open] .path-picker-accept';
  await until(() => evaluate('Boolean(' + ui(confirm + ':not(:disabled)') + ')'), 'allow saving the encrypted Word copy');
  await click(confirm);
  await until(() => existsSync(join(project, protectedCopy)) && evaluate('!' + ui(protect)), 'write the encrypted Word copy to its selected directory');
  assert.equal(readFileSync(join(project, protectedCopy)).subarray(0, 8).toString('hex'), 'd0cf11e0a1b11ae1');
  await encryptedOpen(protectedCopy, copyPassword, true, true);
  await visibleText(mutation);
  savingCopy(protectedCopy);
  passed('DOCX-E265');
  await toggleMax(false);

  await openOffice(base, paper);
  assert.match(await evaluate(ui(paper) + '.innerText'), /Package Custody Register/u);
  await paintedImages(1);
  const before = unzipSync(readFileSync(join(project, base)));
  await bold('Registry witness', base);
  const after = unzipSync(readFileSync(join(project, base)));
  assert.deepEqual(Object.keys(before).sort(), Object.keys(after).sort());
  assert.deepEqual(Object.keys(before).filter(path => Buffer.compare(before[path], after[path]) !== 0), ['word/document.xml']);
  passed('DOCX-V010');
  await edit();
  await hit('open Word Insert tools', '[role=tab][aria-label="插入"]');
  await hit('insert a JPEG through the Word ribbon', '.document-ribbon button[aria-label="图片"]:not(:disabled)');
  const picker = '.path-picker[open]';
  const mediaDirectory = join(project, 'files');
  const jpegPath = join(mediaDirectory, 'monalisa-500x500.jpg');
  const pickerRow = path => picker + ' .path-picker-row[data-path=' + JSON.stringify(path) + ']';
  const idleListing = picker + ' .path-picker-list[aria-busy=false]';
  await until(() => evaluate('Boolean(' + ui(idleListing) + ')'), 'open the Word image picker');
  const address = picker + ' .path-picker-toolbar input';
  await evaluate('(() => { const address = ' + ui(address) + '; address.value = ' + JSON.stringify(mediaDirectory) + '; address.form.requestSubmit(); })()');
  await until(() => evaluate(ui(address) + '?.value === ' + JSON.stringify(mediaDirectory) + ' && Boolean(' + ui(idleListing) + ')'), 'list the test1 media directory');
  await hit('select the test1 JPEG', pickerRow(jpegPath));
  await click(confirm);
  await until(() => evaluate('!' + ui(picker)), 'choose and import the test1 JPEG');
  await saveDocument();
  await reopenSavedOffice(base, paper);
  await paintedImages(2);
  const media = unzipSync(readFileSync(join(project, base)));
  const added = Object.keys(media).find(part => /^word\/media\/.+\.jpg$/u.test(part));
  assert.ok(added);
  assert.deepEqual(media['word/media/image1.png'], before['word/media/image1.png']);
  assert.deepEqual(Buffer.from(media[added]), readFileSync(jpegPath));
  assert.match(Buffer.from(media['[Content_Types].xml']).toString(), /Extension="jpg" ContentType="image\/jpeg"|ContentType="image\/jpeg" Extension="jpg"/u);
  assert.ok(Buffer.from(media['word/_rels/document.xml.rels']).toString().includes('Target="' + added.slice('word/'.length) + '"'));
  savingCopy(base, 'docx-41-jpeg-desktop-save.docx');
  await shot('checklist-docx-41-original-and-new-picture-reopened');
  passed('DOCX-E289', 'DOCX-E290', 'DOCX-E291', 'DOCX-V003', 'DOCX-V004');
  await toggleMax(false);

  await openOffice(strict, paper);
  await bold('Inspection window', strict, 19, 29, 'east canal');
  await edit();
  await packageDetails('Strict');
  savingCopy(strict);
  passed('DOCX-E292');
  await readable('restore the Word reader');
  await toggleMax(false);
  await openOffice(unknown, paper);
  await bold('Approved gate datum', unknown);
  savingCopy(unknown);
  passed('DOCX-V005');
  await toggleMax(false);

  await correctExtension(incorrectExtension, '.docx');
  await toggleMax(false);
  const originalDir = join(mediaFixture, '__echoink_document_fixtures__', 'docx');
  for (const [name, message] of [[legacy, '旧版二进制 Word'], [invalidCrc, 'ZIP checksum']]) {
    await hit('open incompatible package ' + name, '.file-row[aria-label=' + JSON.stringify(name) + ']');
    await visibleText(message, '#notice');
    assert.deepEqual(readFileSync(join(project, name)), readFileSync(join(originalDir, name)));
    if (name === invalidCrc) await visibleText('word/document.xml', '#notice');
  }
  passed('DOCX-P028', 'DOCX-P038');
}
