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
import {readFileSync,copyFileSync} from 'node:fs';
import {join} from 'node:path';
import {strFromU8,unzipSync} from 'fflate';
import {session,book} from './check-docx-shape-drawing-desktop.mjs';
import {chooseProjectFile} from './check-docx-object-files-desktop.mjs';
import {runNativeMenu} from './check-docx-menu-pages-desktop.mjs';
import {paperImportFixtures} from './check-docx-visual-desktop.mjs';

const [,pictures,numbering]=paperImportFixtures;
const sections='docx-02-mixed-sections.docx';
const pair='docx-84-basin-selection-register.docx';
export const mixed=[...book,sections,numbering,pictures];
export const small=[...book,pair];
export const illustrated=[...book,pictures];
const titles=new Map([[sections,'混合纸张与分节'],[numbering,'Pump station commissioning sheet'],
  [pictures,'Valve Marker Inspection Record'],[pair,'Copied content register']]);
const picker='.path-picker[open]';
const tab='.document-ribbon:not([hidden]) [data-office-tab=insert]';
const textFile='[role=menuitem][aria-label="文件中的文字…"]';
const main='word/document.xml',styles='word/styles.xml',lists='word/numbering.xml';
const unique=array=>assert.equal(new Set(array).size,array.length);

export async function checkInsertFile(c){
  const key=process.env.MOKREW_DOCX_SCENARIO,name=book[0];
  const files=(key==='insertMany'?mixed:key==='insertPair'?small:illustrated).slice(1);
  const path=file=>join(c.project,file);
  const bytes=file=>readFileSync(path(file));
  const source=bytes(name),before=unzipSync(source);
  const originals=files.map(file=>{copyFileSync(path(file),join(c.savedChecklistSamples,file));return bytes(file)});
  const {d,t,note,wait,history}=await session(c,key);
  const active=await c.activeDocument();
  const read=async()=>{
    const items=[];
    let offset=0;
    do{
      const page=await t.read({scope:'body',limit:80,offset});
      items.push(...page.items);offset=page.nextOffset;
    }while(offset);
    return items;
  };
  const original=await read(),initial=await d.status();
  const anchor='.office-page p[data-paragraph="'+original[0].id+'"]';
  const verify=async(press)=>{
    const open=async()=>{
      if(press)await press('插入菜单','文件…');
      else{
        if(!await d.node(tab,'n.ariaSelected==="true"'))await d.click(tab);
        if(key==='insertPair'){
          await d.tool('对象附件');await d.observe(textFile);await d.click(textFile);
        }else await d.tool('插入文件内容');
      }
      await d.observe(picker);
    };
    await open();await c.shot(key+'-cancel');
    await d.press('Escape','Escape',27);await c.until(()=>d.node(picker,'!n'),'cancel import');
    assert.equal(await c.activeDocument(),active);assert.deepEqual(await read(),original);
    await wait(initial.cursor);assert.deepEqual(bytes(name),source);
    let current=original;
    const inserted=[];
    for(const [i,file]of files.entries()){
      const previous=current;
      await d.node(anchor,'n.scrollIntoView({block:"center",behavior:"instant"})');
      await d.clickGlyph(anchor,1);await d.idle();
      await open();await chooseProjectFile(c,d,file);
      const depth=initial.cursor+i;
      await wait(depth+1);await d.idle();assert.equal(await c.activeDocument(),active);
      current=await read();
      const added=current.slice(1,current.length-previous.length+1);
      note(file,{count:added.length,first:added[0],last:added.at(-1),next:current[added.length+1]});
      assert.equal(added[0].preview,titles.get(file));
      assert.match(added[0].styleId,/^Import/u);inserted.push(added[0].styleId);unique(inserted);
      assert.equal(current[0].styleId,'Title');assert.equal(current[0].id,original[0].id);
      assert.deepEqual(current[added.length+1],previous[1]);
      if(file===pair){
        assert.equal(added.length,2);assert.equal(added[1].preview,'Blank register checkpoint.');
        assert.equal(added[1].styleId,undefined);
      }
      if(file===sections)assert.equal(added.at(-1).preview,'SECTION C END');
      if(file===pictures)assert.equal(added.filter(i=>i.type==='image').length,2);
      await c.shot(key+'-insert-'+i);
      await history('撤销',depth);assert.deepEqual(await read(),previous);
      await history('重做',depth+1);assert.deepEqual(await read(),current);
    }
    // Native menus can finish undo/redo before the new layout has been mounted.
    await c.until(async()=>{
      try{
        const page=await t.read({scope:'page',page:1,limit:100});
        return page.items.some(p=>p.paragraphId===current[1].id)
          && page.pageCount===await c.evaluate('document.querySelectorAll(".document-body .office-page[data-document-page]").length');
      }catch(e){if(!/排版|分页|布局|页面/u.test(String(e)))throw e}
    },'inserted title mounted in the live layout');
    const pages=await t.pages('imported');
    assert.ok(pages.every(page=>page.sectionId==='word:section:0'));
    await t.reopen();
    const restored=await read();assert.deepEqual(restored,current);
    const again=await t.pages('reopened-pages');
    assert.deepEqual(again.map(p=>p.items),pages.map(p=>p.items));
    const parts=unzipSync(bytes(name)),xml=key=>strFromU8(parts[key]);
    const occurrences=(path,re)=>[...xml(path).matchAll(re)].map(m=>m[1]);
    const sectionsOf=txt=>txt.match(/<w:sectPr\b[^]*?<\/w:sectPr>/gu);
    assert.deepEqual(sectionsOf(xml(main)),sectionsOf(strFromU8(before[main])));
    const styleIds=occurrences(styles,/<w:style\b[^>]* w:styleId="([^"]+)"/gu);
    unique(styleIds);for(const id of [...inserted,'Title'])assert.ok(styleIds.includes(id));
    const rels=xml('word/_rels/document.xml.rels');
    assert.doesNotMatch(rels,/relationships\/oleObject"/u);
    const images=Object.keys(parts).filter(p=>p.startsWith('word/media/import-'));
    if(files.includes(pictures)){
      const partsOf=unzipSync(originals[files.indexOf(pictures)]);
      const sourceImages=Object.keys(partsOf).filter(k=>k.startsWith('word/media/'));
      for(const key of sourceImages)assert.ok(images.some(id=>Buffer.from(parts[id]).equals(partsOf[key])));
      const imported=[...rels.matchAll(/<Relationship\b[^>]*Target="media\/import-[^"]+"[^>]*>/gu)];
      assert.equal(imported.length,sourceImages.length);
      assert.equal(sourceImages.length,1);
      const id=imported[0][0].match(/ Id="([^"]+)"/u)[1];
      assert.equal(occurrences(main,/<a:blip\b[^>]* r:embed="([^"]+)"/gu).filter(i=>i===id).length,2);
      for(const k of Object.keys(before).filter(k=>k.startsWith('word/media/')))assert.deepEqual(parts[k],before[k]);
    }
    const numbers=occurrences(lists,/<w:num\b[^>]* w:numId="([^"]+)"/gu);
    const assigned=occurrences(main,/<w:numId w:val="([^"]+)"/gu);
    if(files.includes(numbering)){
      unique(numbers);assert.ok(assigned.length>=16);assert.match(xml(lists),/<w:numPicBullet/u);
      for(const id of assigned)assert.ok(numbers.includes(id)||id==='0');
    }
    note('reopened',{inserted,images,numbers,assigned,sections:sectionsOf(xml(main)),items:restored});
    files.forEach((file,i)=>assert.deepEqual(bytes(file),originals[i]));
    await c.shot(key+'-reopened');c.passed(key);
  };
  if(key==='nativeInsertFile')return runNativeMenu(c,key,verify);
  await verify();
}
