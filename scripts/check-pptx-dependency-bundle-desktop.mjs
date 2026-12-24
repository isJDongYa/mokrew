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
import { copyFileSync, existsSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync, strFromU8 } from 'fflate';

const name = 'pptx-83-licensed-presentation-dependencies.pptx';
const license = 'pptx-83-geist-OFL.txt';
export const pptxDependencyBundleFixtures = [name,license];
const assetIds = ['ppt/media/authorized-beacon.png','ppt/media/authorized-cue.wav','ppt/fonts/Geist-Regular.ttf'];
const limited = 'ppt/fonts/document-only-EOT.fntdata';
const pending = 'ppt/media/unselected-draft.png';
const downloadedName = 'pptx-83-licensed-presentation-dependencies-dependencies.zip';

export async function checkPptxDependencyBundleDesktop(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, hit, ui, resize, shot,
    waitForForm, project, savedChecklistSamples, passed, activeDocument, host, call, readable } = context;
  const path = join(project,name);
  const original = unzipSync(readFileSync(path));
  const terms = readFileSync(join(project,license),'utf8').trim();
  const surface = '.document-body .slide-surface';
  const paper = surface + '[data-document-page="1"]:not([hidden])';
  const beacon = paper + ' [data-slide-text-object="slide:4"]';
  const ribbon = '.document-ribbon:not([hidden]) ';
  const edit = () => hit('open editable local presentation','button.document-mode[aria-label="编辑"]');
  const dispatch = (view,extra={}) => activeDocument().then(id => host.runtime.dispatch('document.preview',{id,view,...extra}));
  const dialog = 'dialog.office-dependency-bundle[open]';
  const row = id => dialog + ' [data-dependency-id=' + JSON.stringify(id) + ']';
  const select = id => row(id) + ' input[type=checkbox]';
  const submit = dialog + ' button[aria-label="下载 ZIP"]';
  const checkRendered = () => until(() => evaluate(`(() => {
    const img = ${ui(beacon + ' img')};
    return img?.complete === true && img.naturalWidth === 260 && img.getBoundingClientRect().width>100;
  })()`),'native authorized media renders as the authored beacon artwork');
  const selectBeacon = async () => {
    await hit('select authorized graphic',beacon+'[data-slide-shape]');
    await hit('open the selected image’s object format tab',ribbon + '[role=tab][data-office-tab=shape]');
  };
  const actualAlt = expected => until(() => evaluate(ui(beacon + ' img') + '?.alt === ' + JSON.stringify(expected)),
    'read the corresponding native alternative from the actual image');
  async function showDialog() {
    await hit('open presentation File menu',ribbon + '.office-file-menu');
    await hit('open dependency packaging menu','[role=menuitem][aria-label="打包演示文稿依赖"]');
    await until(() => evaluate('Boolean(' + ui(dialog) + ')'),'native dependency inspection dialog appears');
  }

  await resize(1650,1020);
  await openOffice(name,paper);
  await edit();
  await checkRendered();
  await selectBeacon();
  const originalAlternative = await evaluate(ui(beacon + ' img') + '.alt');
  await hit('edit accessibility description',ribbon + 'button[aria-label="替代文字"]');
  await until(() => evaluate('Boolean(document.querySelector(".form-popover form textarea[aria-label=说明]"))'),'the alternate text form opens');
  await evaluate(`(() => {
    const field = document.querySelector('.form-popover form textarea[aria-label=说明]');
    field.value = 'Harbor cue illustration';
    field.form.requestSubmit();
  })()`);
  await waitForForm();
  await actualAlt('Harbor cue illustration');
  await hit('undo the alternative text edit', '.office-quick-actions button[aria-label="撤销"]:not(:disabled)');
  await actualAlt(originalAlternative);
  await hit('redo the alternative text edit', '.office-quick-actions button[aria-label="重做"]:not(:disabled)');
  await actualAlt('Harbor cue illustration');
  await saveDocument();
  const nativeSaved = readFileSync(path);
  const changed = unzipSync(nativeSaved);
  assert.match(strFromU8(changed['ppt/slides/slide1.xml']),/descr="Harbor cue illustration"/u);
  for (const [part,data] of Object.entries(original)) if (part!=='ppt/slides/slide1.xml') {
    assert.ok(Buffer.from(changed[part]).equals(Buffer.from(data)),part);
  }
  await reopenSavedOffice(name,surface);
  await checkRendered();
  await actualAlt('Harbor cue illustration');
  await shot('checklist-pptx-83-native-alternative-text-after-reopen');
  passed('PPTX-E205');
  await edit();
  await checkRendered();
  await showDialog();
  await until(() => evaluate('Boolean(' + ui(row(limited)+'[data-dependency-status="font-document-only"]')+')'),
    'font with preview-and-print restriction is explicitly identified');
  assert.equal(await evaluate('Boolean(' + ui(select(limited))+')'),false);
  assert.equal(await evaluate('Boolean(' + ui(row('ppt/media/unrelated-orphan.png'))+')'),false);
  assert.equal(await evaluate(ui(dialog)+'?.innerText.includes("example.invalid")'),false);
  assert.equal(await evaluate(ui(submit)+'?.disabled'),true);
  for (const id of assetIds) await hit('confirm rights for '+id,select(id));
  assert.equal(await evaluate(ui(select(pending))+'?.checked'),false);
  assert.equal(await evaluate(ui(submit)+'?.disabled'),true);
  const notice = ui(row(assetIds[2])+' textarea');
  await evaluate(`(() => {
    const notice = ${notice};
    notice.value = ${JSON.stringify(terms)};
    notice.dispatchEvent(new Event('input',{ bubbles:true }));
  })()`);
  assert.equal(await evaluate(ui(submit)+'?.disabled'),false);
  await shot('checklist-pptx-83-dependency-bundle-permissions');
  const dest = savedChecklistSamples ?? project;
  mkdirSync(dest,{recursive:true});
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:dest});
  const downloaded = join(dest,downloadedName);
  try {
    await hit('download the authorized dependencies',submit);
    await until(() => existsSync(downloaded),'desktop downloads actual dependency ZIP');
  } finally { await call('Page.setDownloadBehavior',{behavior:'default'}) }
  const bundle = unzipSync(readFileSync(downloaded));
  const manifest = JSON.parse(strFromU8(bundle['manifest.json']));
  assert.deepEqual(manifest.assets.map(asset=>asset.sourcePart).sort(),[...assetIds].sort());
  for (const asset of manifest.assets) {
    assert.ok(asset.permissionConfirmed);
    assert.ok(Buffer.from(bundle[asset.path]).equals(Buffer.from(original[asset.sourcePart])));
  }
  const font = manifest.assets.find(asset=>asset.category==='font');
  assert.ok(strFromU8(bundle[font.licensePath]).includes(terms));
  assert.equal(Object.keys(bundle).length,5);
  const reasons = Object.fromEntries(manifest.excluded.map(row => [row.reason,row.count]));
  assert.equal(reasons['not-fetched'],1);
  assert.equal(reasons['font-document-only'],1);
  assert.equal(reasons['not-selected'],1);
  assert.doesNotMatch(JSON.stringify(manifest),/example\.invalid|unselected-draft|document-only-EOT/u);
  const audio = manifest.assets.find(item => item.category === 'audio');
  const picture = manifest.assets.find(item => item.category === 'image');
  const encoded = item => JSON.stringify(Buffer.from(bundle[item.path]).toString('base64'));
  await call('Network.enable');
  await call('Network.emulateNetworkConditions', {offline:true,latency:0,downloadThroughput:0,uploadThroughput:0});
  try {
    const offline = await evaluate(`(async () => {
      const bytes = data => Uint8Array.from(atob(data), c => c.charCodeAt(0));
      const ctx = new OfflineAudioContext(1,48000,48000);
      const decoded = await ctx.decodeAudioData(bytes(${encoded(audio)}).buffer);
      const source = ctx.createBufferSource();
      source.buffer = decoded;
      source.connect(ctx.destination);
      source.start();
      const track = await ctx.startRendering();
      const image = await createImageBitmap(new Blob([bytes(${encoded(picture)})],{type:'image/png'}));
      const face = await new FontFace('TransferTest',bytes(${encoded(font)}).buffer).load();
      return { audible: track.getChannelData(0).some(value=>Math.abs(value)>.001), width:image.width, loaded: face.status };
    })()`);
    assert.deepEqual(offline,{audible:true,width:260,loaded:'loaded'});
    // The desktop shell talks to its own loopback document service. Keep that
    // channel up for reopening while blocking every external URI in this file.
    await call('Network.emulateNetworkConditions', {offline:false,latency:0,downloadThroughput:-1,uploadThroughput:-1});
    const { external } = (await dispatch('presentation-dependencies')).content;
    assert.equal(external.length,1);
    await call('Network.setBlockedURLs', { urls:external });
    await reopenSavedOffice(name,surface);
    await checkRendered();
    await hit('play the embedded cue in a cold offline copy', paper + ' .office-slide-media-frame button.office-slide-play');
    await until(() => evaluate(ui(paper + ' .office-slide-media-frame audio') + '?.currentTime > 0.05'), 'advance native media offline');
    await edit();
  } finally {
    await call('Network.setBlockedURLs', {urls:[]});
    await call('Network.emulateNetworkConditions', {offline:false,latency:0,downloadThroughput:-1,uploadThroughput:-1});
  }
  const latest = await dispatch('presentation-dependencies');
  assert.equal(latest.document.dirty,false);
  assert.ok(nativeSaved.equals(readFileSync(path)));
  if (savedChecklistSamples) {
    copyFileSync(path,join(savedChecklistSamples,'pptx-83-dependencies-desktop-reopened.pptx'));
    copyFileSync(downloaded,join(savedChecklistSamples,'pptx-83-authorized-dependencies-desktop.zip'));
  }
  passed('PPTX-E352');
  await until(() => evaluate('!' + ui(dialog)), 'leave the dependencies inspector after writing the zip');

  const beforeCopy = await dispatch('presentation-revision');
  await hit('open File for an isolated delivery copy',ribbon + '.office-file-menu');
  await hit('inspect what will be removed','[role=menuitem][aria-label="清理交付副本"]');
  const deliver = dialog + ' button[aria-label="下载清理后的副本"]';
  await until(() => evaluate(ui(deliver) + '?.disabled === true'), 'require an explicit cleanup scope');
  await hit('choose author fields',dialog + ' input[name=personalProperties]');
  await until(() => evaluate(ui(deliver) + '?.disabled === false'), 'review the AST-bound impact before export');
  await shot('checklist-pptx-83-delivery-scope');
  const target = join(dest,name.replace('.pptx','-交付副本.pptx'));
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:dest});
  try {
    await hit('export a delivery copy',deliver);
    await until(() => existsSync(target), 'save the separate delivery PPTX');
  } finally { await call('Page.setDownloadBehavior',{behavior:'default'}) }
  const delivered = unzipSync(readFileSync(target));
  if (delivered['docProps/core.xml']) assert.doesNotMatch(strFromU8(delivered['docProps/core.xml']),/:(creator|lastModifiedBy)>/u);
  assert.match(strFromU8(delivered['ppt/slides/slide1.xml']),/descr="Harbor cue illustration"/u);
  const afterCopy = await dispatch('presentation-revision');
  assert.equal(afterCopy.content.revision,beforeCopy.content.revision);
  assert.equal(afterCopy.document.dirty,false);
  assert.ok(nativeSaved.equals(readFileSync(path)));
  const decorative = ribbon + 'button[aria-label="标记为装饰性"]';
  const mark = async (pressed, next) => {
    await selectBeacon();
    await hit('change the image’s native decorative property', decorative + '[aria-pressed=' + JSON.stringify(String(pressed)) + ']');
    await until(() => evaluate(ui(decorative) + '?.getAttribute("aria-pressed") === ' + JSON.stringify(String(next))),
      'report the staged AST state through the ribbon');
    const projection = await dispatch('pptx-agent-ast', { selector: { scope: 'shape', page: 1, shapeId: '4' } });
    assert.equal(projection.content.pptx.shape.decorative, next);
    await readable('render the staged accessibility change in the reader');
    await checkRendered();
    await actualAlt(next ? '' : 'Harbor cue illustration');
    assert.equal(await evaluate(ui(beacon) + '?.getAttribute("aria-hidden")'), next ? 'true' : null);
    await edit();
    await saveDocument();
    await reopenSavedOffice(name,surface);
    await checkRendered();
    await actualAlt(next ? '' : 'Harbor cue illustration');
    assert.equal(await evaluate(ui(beacon) + '?.getAttribute("aria-hidden")'), next ? 'true' : null);
    await shot('checklist-pptx-83-native-decorative-' + next + '-cold');
    if (savedChecklistSamples) copyFileSync(path, join(savedChecklistSamples, 'pptx-83-decorative-' + next + '-cold.pptx'));
  };
  await mark(false, true);
  await edit();
  await mark(true, false);
  passed('PPTX-E206');
}
