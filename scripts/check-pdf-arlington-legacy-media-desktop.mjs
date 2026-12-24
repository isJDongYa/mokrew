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
import {basename} from 'node:path';

export const pdfLegacyMediaFixtures=[
    'arlington-legacy-sound/pdf17-equipment-sound-library.pdf',
    'arlington-rich-media-views/pdf17-adobe3-reservoir-console.pdf',
];

export async function checkPdfLegacyMediaDesktop({openOffice,reopenSavedOffice,saveDocument,evaluate,until,shot,passed,
    hit,toggleMax,resize,ui,host,activeDocument}) {
    const reader='.document-reading-controls:not([hidden]) ';
    const ribbon='.document-ribbon:not([hidden]) ';
    const modal='.pdf-special-annotations[open]';
    const paper='.pdf-stage[data-page="1"]:not([hidden]) canvas.pdf-page';
    const button=label=>'button[aria-label='+JSON.stringify(label)+']:not(:disabled)';
    const inspector=button('媒体与印刷批注');
    const listen=modal+' fieldset[data-pdf-special-annotation="Sound"] button[data-pdf-media-name]';
    const audio=modal+' audio.pdf-embedded-media-player';
    const close=()=>hit('close media inspector',modal+' '+button('关闭'));

    await resize(1500,950);
    await openOffice(basename(pdfLegacyMediaFixtures[0]),paper);
    await hit('inspect a historical PDF sound annotation',reader+inspector);
    assert.equal(await evaluate(`${ui(modal)}.querySelectorAll('audio').length`),0);
    await hit('load the original packed PDF Sound data',listen);
    await until(()=>evaluate(`(() => {
      const player=${ui(audio)};
      return player?.readyState>=1 && player.controls && player.paused && player.duration>.12;
    })()`),'Chromium decodes the original PDF waveform as playable PCM');
    assert.equal(await evaluate(`${ui(audio)}.play().then(()=>true)`),true);
    await until(()=>evaluate(`${ui(audio)}?.currentTime>.07`),'advance the actual browser audio playback clock');
    await shot('pdf-legacy-sound-audible-timeline');
    await close();
    await toggleMax(false);

    const file=basename(pdfLegacyMediaFixtures[1]);
    const viewName='Outlet reading stable';
    const viewButton=modal+' '+button('预览视图 · '+viewName);
    const image=modal+' figure.pdf-geometry-preview img';
    async function showCapturedView() {
      await hit('open authored alternate rich-media view',viewButton);
      await until(()=>evaluate(`(() => {
        const image=${ui(image)};
        if (!image?.complete || image.naturalWidth!==128 || image.naturalHeight!==72 || image.alt!==${JSON.stringify(viewName)}) return false;
        const canvas=document.createElement('canvas');
        canvas.width=128; canvas.height=72;
        const context=canvas.getContext('2d');
        context.drawImage(image,0,0);
        return [...context.getImageData(42,30,1,1).data].join(',')==='141,60,45,255';
      })()`),'paint authored rich-media snapshot at actual RGB values');
    }
    await openOffice(file,paper);
    await hit('switch to native PDF editing',button('编辑'));
    await hit('open the annotation ribbon',ribbon+'[role=tab][aria-label="批注"]');
    await hit('open editing media inspector',ribbon+inspector);
    assert.match(await evaluate(`${ui(modal)}.textContent`),/Intake alignment · 0.5 s/u);
    assert.match(await evaluate(`${ui(modal)}.textContent`),/Outlet reading stable · 1.5 s/u);
    await showCapturedView();
    await shot('pdf-rich-media-snapshot-activation');
    await hit('save the authored alternate initial view',modal+' '+button('设为初始视图'));
    await until(()=>evaluate('!'+ui(modal)),'close inspector after native activation edit');
    await saveDocument();
    await reopenSavedOffice(file,paper);
    const snapshot=(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content;
    assert.equal(snapshot.annotationIndex[0].specialized.controls.view.name,viewName);
    await hit('inspect the saved rich-media view after reopen',reader+inspector);
    await showCapturedView();
    await close();
    await toggleMax(false);
    passed('PDF legacy Sound playback and Adobe rich-media view snapshot and native activation editing');
}
