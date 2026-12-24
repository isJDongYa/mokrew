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
import { createHash } from 'node:crypto';
import { copyFileSync, existsSync, readFileSync, writeFileSync } from 'node:fs';
import { basename, join } from 'node:path';
import { unzipSync } from 'fflate';

const fixture = 'regressions/xsd-modify-verifier/pptx-strict-portable-modify-verifier.pptx';
export const pptxModifyVerifierLifecycleFixtures = [fixture];
export const pptxTransitionalVerifierFixtures = ['application-extension','legacy','mokrew-registered-extension','portable']
  .map(kind=>'regressions/xsd-modify-verifier/pptx-transitional-'+kind+'-modify-verifier.pptx');
export const portableVerifierCopies=[fixture,...pptxTransitionalVerifierFixtures];
export async function checkVerifierCopies(context) {
  for (const sample of portableVerifierCopies) await checkPptxModifyVerifierLifecycleDesktop(context,sample,true);
}
export async function checkPptxTransitionalVerifierDesktop(context) {
  for (const sample of pptxTransitionalVerifierFixtures) await checkPptxModifyVerifierLifecycleDesktop(context,sample);
}
export async function checkPptxModifyVerifierLifecycleDesktop(context,fixture=pptxModifyVerifierLifecycleFixtures[0],asCopy=false) {
  const {activeDocument,evaluate,hit,host,openOffice,passed,project,reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,toggleMax,ui,until,valueOf} = context;
  const name = basename(fixture);
  const strict = name.startsWith('pptx-strict-');
  const path = join(project,name);
  const source = readFileSync(path);
  const canvas = '.document-body .slide-surface[data-document-page="1"]:not([hidden])';
  const title = canvas + ' [data-slide-text-object="slide:2"]';
  const prompt = '.presentation-modify-unlock-dialog[open]';
  const reader = '.document-reading-controls:not([hidden])';
  const edit = 'button.document-mode[aria-label="编辑"]';
  const modeRead = 'button.document-mode[aria-label="只读"]';
  const password = prompt + ' input[type=password][aria-label="修改密码"]';
  const secret = 'Mokrew 口令🧪 sample';
  const has = (selector,label) => until(() => evaluate('Boolean(' + ui(selector) + ')'),label);
  const absent = (selector,label) => until(() => evaluate('!' + ui(selector)),label);
  const code = (action,args={}) => activeDocument().then(id => host.runtime.dispatch(action,{...args,id}));
  const enter = async value => {
    await has(password,'password control owns the modification credential');
    await valueOf(password,value);
    await hit('verify the modification password',prompt + ' button[aria-label="解锁"]:not(:disabled)');
  };
  const after = await (async () => {
    await resize(1660,1020);
    await openOffice(name,canvas);
    await has(reader,'protected file visible in the reader');
    assert.equal(await evaluate(ui(title) + '.textContent.trim()'),strict?'Strict channel survey':'Native shape order');
    assert.equal(await evaluate('Boolean(' + ui('.presentation-unlock-dialog') + ')'),false);
    assert.equal((await code('document.status')).mode,'read');
    await shot('pptx-modify-verifier-readable');

    await hit('request editing for the first time',edit);
    if (name.includes('application-extension')) {
      const notice = await until(async()=>{
        const text=await evaluate(ui('#notice')+'?.innerText');
        return text?.includes('当前只能预览')&&text;
      },'unknown application mapping must stay read-only');
      assert.equal((await code('document.status')).mode,'read');
      assert.deepEqual(source,readFileSync(path));
      const sha256=createHash('sha256').update(source).digest('hex');
      if (!asCopy) return {fixture,sourceSha256:sha256,notice,readOnly:true};
      const output = 'protected-'+name, target = join(project,output);
      const picker = '.path-picker[open]', field = picker+' .path-picker-details input';
      const copyAction = 'button[aria-label="另存受保护副本"]';
      const showPicker = async () => {
        if (!await evaluate(ui(copyAction)+'?.getClientRects().length > 0')) await hit('more reading tools', '.slide-reader-more');
        await hit('save protected preview as a separate copy',copyAction);
        await has(field,'choose path in a protected preview');
        await has(picker+' .path-picker-notice','explain the unsupported verifier');
        const warning = await evaluate(ui(picker+' .path-picker-notice')+'.innerText');
        assert.match(warning,/保留原修改限制.*仍只能预览/u);
        return warning;
      };
      assert.equal(existsSync(target),false);
      const warning = await showPicker();
      await valueOf(field,output);
      await hit('cancel the protected copy',picker+' button[aria-label="取消"]');
      await absent(picker,'dismissed protected picker');
      assert.equal(existsSync(target),false);
      assert.deepEqual(readFileSync(path),source);
      await assert.rejects(code('document.save'),/当前只能预览/u);
      assert.equal(await showPicker(),warning);
      await valueOf(field,output);
      await hit('write protected preview copy',picker+' .path-picker-accept:not(:disabled)');
      await until(()=>existsSync(target),'opaque protected copy on disk');
      await has('.tab[data-active=true] button[aria-label="'+output+'"]','protected copy is active');
      assert.deepEqual(readFileSync(target),source);
      await reopenSavedOffice(output,canvas);
      await hit('copy still requires original protection',edit);
      await until(()=>evaluate(ui('#notice')+'?.innerText.includes("当前只能预览")'),'unknown verifier remains enforced');
      assert.equal((await code('document.status')).mode,'read');
      assert.deepEqual(readFileSync(path),source);
      assert.deepEqual(readFileSync(target),source);
      copyFileSync(target,join(savedChecklistSamples,output));
      return {fixture,sourceSha256:sha256,notice,warning,output,savedSha256:sha256,cancelled:true,readOnly:true};
    }
    await has(prompt,'modification password modal appears in the reader');
    assert.equal(await evaluate('window.document.activeElement === ' + ui(password)),true);
    await hit('return to read-only without granting editing',prompt + ' button[aria-label="关闭"]');
    await absent('.presentation-modify-unlock-dialog','the cancelled unlock dialog is removed');
    await has(edit+':not([aria-busy])','the cancelled mode request has settled');
    assert.equal((await code('document.status')).mode,'read');

    await hit('request editing again',edit);
    await enter(secret+'x');
    await until(() => evaluate(ui(prompt + ' [role=status]') + '?.textContent.includes("密码不正确")'),
      'wrong password stays in same dialog and read-only mode');
    assert.equal((await code('document.status')).mode,'read');
    assert.equal(await evaluate('Boolean(' + ui(modeRead) + ')'),false);
    await shot('pptx-modify-verifier-wrong-password');

    await enter(secret);
    await absent(prompt,'successful authentication clears password input and modal');
    await has(modeRead,'editable ribbon replaces reader');
    const unlocked = await code('document.status');
    assert.equal(unlocked.mode,'edit');
    assert.equal(unlocked.dirty,false);
    assert.equal(unlocked.modifyPasswordCredential,undefined);

    await hit('select original PPTX title',title + '[data-slide-shape]');
    await hit('open view ribbon','[role=tab][aria-label="视图"]');
    await hit('open native properties','.document-ribbon:not([hidden]) button[aria-label="属性窗格"]');
    const left = '.document-pane input[aria-label="左（pt）"]:not(:disabled)';
    const prior = await evaluate(ui(title) + '.style.left');
    await valueOf(left,'125');
    const shown = await until(async () => {
      const position = await evaluate(ui(title) + '?.style.left');
      return position && position!==prior ? position : undefined;
    }, 'native slide title moves after verified edit');
    assert.deepEqual(readFileSync(path),source);
    await shot('pptx-modify-verifier-live-edit');
    for (const [action,expected] of [['撤销',prior],['重做',shown]]) {
      const button='.office-quick-actions button[aria-label="'+action+'"]:not(:disabled)';
      await has(button,action);
      await hit(action,button);
      await until(()=>evaluate(ui(title)+'?.style.left==='+JSON.stringify(expected)),action+' authenticated move');
    }
    const output=asCopy?'copy-'+name:name;
    const target=join(project,output);
    if(asCopy){
      assert.equal(existsSync(target),false);
      await hit('show file commands','.document-ribbon:not([hidden]) .office-file-menu');
      await hit('save an independent protected copy','[role=menuitem][aria-label="另存为"]');
      const picker='.path-picker[open]';
      const field=picker+' .path-picker-details input';
      await has(field,'choose copy target');
      assert.match(await evaluate(ui(picker+' .path-picker-notice')+'?.innerText'),/保留修改密码.*再次验证/u);
      await valueOf(field,output);
      await hit('confirm independent copy',picker+' .path-picker-accept:not(:disabled)');
      await until(()=>existsSync(target),'protected copy on disk');
      await has('.tab[data-active=true] button[aria-label="'+output+'"]','new file is active');
      assert.deepEqual(readFileSync(path),source);
    } else await saveDocument();
    const saved = readFileSync(target);
    const originalParts = unzipSync(source);
    const savedParts = unzipSync(saved);
    assert.deepEqual(Object.keys(savedParts).sort(),Object.keys(originalParts).sort());
    const changes = Object.keys(originalParts).filter(part=>!Buffer.from(originalParts[part]).equals(savedParts[part]));
    assert.deepEqual(changes,['ppt/slides/slide1.xml']);
    assert.match(Buffer.from(savedParts['ppt/slides/slide1.xml']).toString(),/<a:off x="1587500" /u);
    assert.match(Buffer.from(savedParts['ppt/presentation.xml']).toString(),/modifyVerifier/u);

    await reopenSavedOffice(output,canvas);
    await has(reader,'cold protected file still reads without password');
    assert.equal(await evaluate(ui(title) + '.style.left'),shown);
    assert.equal((await code('document.status')).mode,'read');
    await shot('pptx-modify-verifier-cold-reader');
    await hit('request edit on the cold protected copy',edit);
    await has(password,'cold re-open requests password again');
    await enter(secret);
    await has(modeRead,'cold protected copy can once again edit only after authentication');
    await absent(prompt,'no credential remains in cold input');
    copyFileSync(target,join(savedChecklistSamples,output));
    if(asCopy)assert.deepEqual(readFileSync(path),source);
    const hash = bytes => createHash('sha256').update(bytes).digest('hex');
    return {fixture,output,asCopy,verifiedNotice:asCopy,sourceSha256:hash(source),savedSha256:hash(saved),changes,leftBefore:prior,leftCold:shown};
  })();
  writeFileSync(join(savedChecklistSamples,strict?'presentation-modify-verifier-desktop.json':name+'.json'),JSON.stringify(after,null,2)+'\n');
  passed(strict?'PPTX-modify-verifier-normal-desktop-unlock':'PPTX-'+name);
  await toggleMax(false);
}
