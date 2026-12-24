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
import { copyFileSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';

const file = 'pdf-53-harbor-tagged-page-duplication.pdf';
export const pdfTaggedPagesFixtures = [file];

export async function checkPdfTaggedPagesDesktop({openOffice, activeDocument, reopenSavedOffice, saveDocument, evaluate, until, shot,
  passed, hit, toggleMax, resize, project, savedChecklistSamples, host, ui}) {
  const look = async page => (await host.runtime.dispatch('document.preview',{ id:await activeDocument(), page })).content;
  const paper = page => '.pdf-stage[data-page="' + page + '"]:not([hidden]) canvas.pdf-page';
  const body = '.document-ribbon:not([hidden]) ';
  const edit = () => hit('activate the native PDF editing ribbon','button.document-mode[aria-label="编辑"]');
  const tab = title => hit('open ' + title + ' ribbon',body+'[role=tab][aria-label='+JSON.stringify(title)+']');
  const button = title => 'button[aria-label='+JSON.stringify(title)+']:not(:disabled)';
  const pixel = () => evaluate(`(() => {
    const canvas = ${ui(paper(1))};
    if (!canvas?.width) return null;
    return Array.from(canvas.getContext('2d').getImageData(Math.round(canvas.width * .16),Math.round(canvas.height * .43),1,1).data);
  })()`);
  const paint = () => until(async () => {
    const p = await pixel();
    return p?.[3] === 255 && p[2] > p[1] && p[1] > p[0] ? p : false;
  },'paint the authored blue inventory box');
  const reliableMappings = async () => {
    const base = await look(1);
    const tree = base.logicalStructure;
    assert.deepEqual(tree.parentTree.entries.map(item => item.key),[2,6,7]);
    const source = tree.parentTree.entries[0].elementRefs;
    const copy = tree.parentTree.entries[2].elementRefs;
    assert.notDeepEqual(copy,source);
    assert.deepEqual(base.pages[0].markedContent.map(item => item.elementIds[0]),source.map(ref => 'struct:' + ref));
    assert.deepEqual((await look(2)).pages[0].markedContent.map(item => item.elementIds[0]),copy.map(ref => 'struct:' + ref));
    assert.deepEqual((await look(3)).pages[0].markedContent.map(item => item.elementIds[0]),tree.parentTree.entries[1].elementRefs.map(ref => 'struct:' + ref));
    return tree;
  };

  await resize(1500,950);
  await openOffice(file,paper(1));
  const color = await paint();
  await edit();
  await tab('页面');
  await hit('duplicate the selected tagged page',body+button('复制页'));
  await until(async () => (await look(1)).pageCount === 3, 'native page insertion adds the cloned tagged page');
  await reliableMappings();
  await saveDocument();
  await reopenSavedOffice(file,paper(1));
  assert.deepEqual(await paint(),color);
  assert.deepEqual((await reliableMappings()).unlinkedElements.orphanedRefs,['19:0']);
  await shot('checklist-pdf-53-tagged-page-duplicate-native-reopened');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{ recursive:true });
    copyFileSync(join(project,file),join(savedChecklistSamples,'pdf-53-desktop-native-reopened.pdf'));
  }

  await edit();
  await tab('保护');
  await hit('open the tagged PDF full rewrite dialog',body+button('生成清理副本'));
  const dialog = '.pdf-clean-copy[open]';
  await until(() => evaluate('Boolean('+ui(dialog)+')'),'show the document copy options');
  await evaluate(`(() => {
    const make = URL.createObjectURL;
    const click = HTMLAnchorElement.prototype.click;
    const assets = new Map();
    URL.createObjectURL = function(blob) {
      const url = make.call(URL,blob);
      if (blob.type === 'application/pdf') assets.set(url,blob);
      return url;
    };
    HTMLAnchorElement.prototype.click = function() {
      if (!this.download.endsWith('-clean.pdf')) return click.call(this);
      const blob = assets.get(this.href);
      if (!blob) throw new Error('PDF rewrite did not produce a document download');
      const reader = new FileReader();
      reader.onload = () => { window.mokrewTaggedRewrite = { name:this.download, base64:String(reader.result).split(',')[1] } };
      reader.readAsDataURL(blob);
    };
    window.mokrewRestoreTaggedRewrite = () => { URL.createObjectURL = make; HTMLAnchorElement.prototype.click = click };
  })()`);
  await hit('download the completely rewritten PDF',dialog+' '+button('下载 PDF 副本'));
  const report = await until(() => evaluate('window.mokrewTaggedRewrite'),'capture the real PDF download');
  await evaluate('window.mokrewRestoreTaggedRewrite()');
  assert.equal(report.name,file.replace('.pdf','-clean.pdf'));
  const rewritten = Buffer.from(report.base64,'base64');
  assert.notDeepEqual(rewritten,readFileSync(join(project,file)));
  // Reopen the downloaded bytes using the existing isolated workbench path.
  await until(() => evaluate('!' + ui(dialog)), 'close the download dialog before reopening the copy');
  writeFileSync(join(project,file),rewritten);
  await reopenSavedOffice(file,paper(1));
  const tree = await reliableMappings();
  assert.equal(tree.unlinkedElements,undefined);
  assert.deepEqual(await paint(),color);
  await shot('checklist-pdf-53-full-tagged-rewrite-reopened');
  if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples,'pdf-53-desktop-clean-copy-reopened.pdf'),rewritten);
  await toggleMax(false);
  passed('PDF-E256','PDF-V020');
}
