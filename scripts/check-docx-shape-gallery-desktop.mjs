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
import {writeFileSync,readFileSync} from 'node:fs';
import {join} from 'node:path';
import {createHash} from 'node:crypto';
import {unzipSync} from 'fflate';
import {localDocxDriver} from './check-docx-visual-desktop.mjs';
import {clickWordRibbon} from './docx-ribbon-controls.mjs';

export const galleryFixtures=['docx-01-operations-handbook.docx'];

export async function checkShapeGallery(context){
  const {resize,mouseClick,call,evaluate,shot,until,passed,saveDocument,reopenSavedOffice,savedChecklistSamples,project}=context;
  const {word,status,scenario,observe,press,roundtrip,clickGlyph}=localDocxDriver(context);
  const name=galleryFixtures[0];
  const page='.document-body .office-page';
  const read=()=>readFileSync(join(project,name));
  const hash=b=>createHash('sha256').update(b).digest('hex');
  const before=hash(read());
  await resize(1600,960);
  await scenario(name);
  const original=await word(),cursor=(await status()).cursor;
  const p=original.blocks.find(p=>p.type==='paragraph'&&p.text?.length>=3);
  await clickGlyph(page+' p[data-paragraph="'+p.id+'"]',1);
  await mouseClick('.document-ribbon:not([hidden]) [data-office-tab=insert]');
  const open=async()=>{
    await clickWordRibbon(context,'button[aria-label="插入形状"]');
    await observe('[data-word-shape-preset=ellipse] svg path');
  };
  const items=()=>evaluate('Array.from(document.querySelectorAll(".menu [data-word-shape-preset]"),e=>({preset:e.dataset.wordShapePreset,label:e.parentElement.ariaLabel,paths:[...e.querySelectorAll("path")].map(p=>p.getAttribute("d"))}))');
  await open();
  const found=await items();
  assert.equal(found.length,7);
  const groups=await evaluate('Array.from(document.querySelectorAll(".menu [aria-haspopup=menu]"),b=>b.ariaLabel)');
  assert.equal(groups.length,10);
  const pick=async label=>{
    const selector='.menu [role=menuitem][aria-label="'+label+'"]';
    await evaluate('document.querySelector('+JSON.stringify(selector)+').scrollIntoView({block:"nearest"})');
    await mouseClick(selector);
    await observe('.word-shape-tile path');
  };
  await shot('gallery-root');
  for(const label of groups){
    await pick(label);
    const cells=(await items()).filter(cell=>!found.some(current=>current.preset===cell.preset));
    assert.ok(cells.length,label);
    found.push(...cells);
    if(['流程图','箭头','线条与连接符'].includes(label))await shot('gallery-'+cells[0].preset);
    await press('ArrowLeft','ArrowLeft',37);
    await until(()=>evaluate('!document.querySelector(".word-shape-tile")'),'return to gallery categories');
    if(!await evaluate('Boolean(document.querySelector(".word-shape-sample"))'))await open();
  }
  assert.equal(found.length,187);
  for(const entry of found)assert.ok(entry.label && entry.paths.length && entry.paths.every(d=>d&&!/NaN|Infinity/u.test(d)),entry.preset);
  assert.equal((await status()).cursor,cursor);
  assert.equal(hash(read()),before);
  await pick('星与旗帜');
  await mouseClick('.menu [role=menuitem][aria-label="五角星"]');
  await observe('[data-word-place-text-box="word.insertShape"]');
  const start=await evaluate('(()=>{const r=document.querySelector(".office-page").getBoundingClientRect();return {x:r.left+r.width*.63,y:r.top+r.height*.30}})()');
  const end={x:start.x+125,y:start.y+110};
  await call('Input.dispatchMouseEvent',{type:'mousePressed',...start,button:'left',buttons:1,clickCount:1});
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...end,button:'left',buttons:1});
  await observe('.word-text-box-placement');
  await call('Input.dispatchMouseEvent',{type:'mouseReleased',...end,button:'left',clickCount:1});
  const star=w=>w.blocks.some(b=>b.drawingKind==='shape'&&b.geometry==='star5');
  assert.equal(star(original),false);
  await until(async()=>star(await word()),'one five-point star');
  const surface=page+' [data-word-shape-geometry="star5"] svg path';
  await observe(surface);
  await shot('gallery-star');
  await roundtrip(w=>!star(w),star);
  await saveDocument();
  await reopenSavedOffice(name,page);
  assert.ok(star(await word()));
  await observe(surface);
  assert.equal(await evaluate('document.querySelectorAll(".word-text-box-placement,[data-word-place-text-box]").length'),0);
  assert.match(Buffer.from(unzipSync(read())['word/document.xml']).toString(),/prst="star5"/u);
  await shot('gallery-star-cold');
  const result={before,after:hash(read()),groups,presets:found.map(({preset,label,paths})=>[preset,label,paths.length]),start,end};
  if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'shape-gallery.json'),JSON.stringify(result,null,2)+'\n');
  passed('DOCX-GP-GALLERY');
}
