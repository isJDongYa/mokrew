import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { copyFileSync, readFileSync, writeFileSync } from 'node:fs';
import { basename, join } from 'node:path';
import { unzipSync } from 'fflate';

const fixture = 'regressions/xsd-modify-verifier/pptx-strict-portable-modify-verifier.pptx';
export const pptxModifyVerifierLifecycleFixtures = [fixture];
export async function checkPptxModifyVerifierLifecycleDesktop(context) {
  const {activeDocument,evaluate,hit,host,openOffice,passed,project,reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,toggleMax,ui,until,valueOf} = context;
  const name = basename(fixture);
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
    assert.equal(await evaluate(ui(title) + '.textContent.trim()'),'Strict channel survey');
    assert.equal(await evaluate('Boolean(' + ui('.presentation-unlock-dialog') + ')'),false);
    assert.equal((await code('document.status')).mode,'read');
    await shot('pptx-modify-verifier-readable');

    await hit('request editing for the first time',edit);
    await has(prompt,'modification password modal appears in the reader');
    assert.equal(await evaluate('window.document.activeElement === ' + ui(password)),true);
    await hit('return to read-only without granting editing',prompt + ' button[aria-label="关闭"]');
    await absent(prompt,'the cancelled unlock dialog is cleared');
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
    await saveDocument();
    const saved = readFileSync(path);
    const originalParts = unzipSync(source);
    const savedParts = unzipSync(saved);
    assert.deepEqual(Object.keys(savedParts).sort(),Object.keys(originalParts).sort());
    const changes = Object.keys(originalParts).filter(part=>!Buffer.from(originalParts[part]).equals(savedParts[part]));
    assert.deepEqual(changes,['ppt/slides/slide1.xml']);
    assert.match(Buffer.from(savedParts['ppt/slides/slide1.xml']).toString(),/<a:off x="1587500" /u);
    assert.match(Buffer.from(savedParts['ppt/presentation.xml']).toString(),/modifyVerifier/u);

    await reopenSavedOffice(name,canvas);
    await has(reader,'cold protected file still reads without password');
    assert.equal(await evaluate(ui(title) + '.style.left'),shown);
    assert.equal((await code('document.status')).mode,'read');
    await shot('pptx-modify-verifier-cold-reader');
    await hit('request edit on the cold protected copy',edit);
    await has(password,'cold re-open requests password again');
    await enter(secret);
    await has(modeRead,'cold protected copy can once again edit only after authentication');
    await absent(prompt,'no credential remains in cold input');
    copyFileSync(path,join(savedChecklistSamples,name));
    const hash = bytes => createHash('sha256').update(bytes).digest('hex');
    return {fixture,sourceSha256:hash(source),savedSha256:hash(saved),changes,leftBefore:prior,leftCold:shown};
  })();
  writeFileSync(join(savedChecklistSamples,'presentation-modify-verifier-desktop.json'),JSON.stringify(after,null,2)+'\n');
  passed('PPTX-modify-verifier-normal-desktop-unlock');
  await toggleMax(false);
}
