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
import { copyFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';

const name='docx-97-basin-native-groups.docx';
export const wordNativeGroupingFixtures=[name];
const paper='.document-body .office-page[data-document-page="1"]';
const editable= '[role=tab][aria-label="图形格式"]';
const ids=['970','971','972'];
const selected=id=>paper+' [data-word-group-member="'+id+'"]';
const standAlone=id=>id==='972' ? paper+' [data-word-picture="972"] .word-picture-surface' : paper+' [data-word-native-shape="'+id+'"]';
const action=label=>'.document-ribbon button[aria-label="'+label+'"]:not(:disabled)';
const groupInside='.word-shape-group';

export async function checkDocxNativeGrouping({openOffice,reopenSavedOffice,saveDocument,activeDocument,evaluate,until,shot,
  passed,hit,mouseClick,toggleMax,resize,project,savedChecklistSamples,host,ui,call,tree}){
  const file=join(project,name);
  const original=unzipSync(readFileSync(file));
  const current=async()=> (await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench'})).content.word;
  const findImages=word=>word.blocks.flatMap(block=>(block.runs ?? []).map(run=>run.image)).filter(Boolean);
  const shapeBounds=selector=>evaluate(`(() => {
    const page=${ui(paper)}.getBoundingClientRect();
    const el=${ui(selector)}.getBoundingClientRect();
    return [el.x-page.x,el.y-page.y,el.width,el.height].map(length=>length/page.width);
  })()`);
  const positions=selectors=>Promise.all(selectors.map(shapeBounds));
  const near=(left,right)=>left.forEach((box,index)=>box.forEach((number,at)=>
    assert.ok(Math.abs(number-right[index][at])<.0025,'preserve physical drawing '+index+' coordinate '+at+' '+number+' versus '+right[index][at])));
  const enter=()=>hit('open native edit mode','button.document-mode[aria-label="编辑"]');
  async function plusClick(selector){
    const point=await evaluate(`(() => {
      const frame=${ui(selector)};
      const rect=frame.getBoundingClientRect(),x=rect.x+rect.width/2,y=rect.y+rect.height/2;
      if (!frame.contains(document.elementFromPoint(x,y))) throw new Error('The selectable member is outside the visible page.');
      return {x,y};
    })()`);
    const modifiers=await evaluate('navigator.platform.startsWith("Mac") ? 4 : 2');
    await call('Input.dispatchMouseEvent',{type:'mousePressed',...point,modifiers,button:'left',buttons:1,clickCount:1});
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',...point,modifiers,button:'left',clickCount:1});
  }
  function assets(bits){
    return Object.fromEntries(Object.entries(bits).filter(([path])=>path.startsWith('word/media/')).map(([path,value])=>[path,Buffer.from(value)]));
  }
  await resize(1560,960);
  await openOffice(name,paper);
  const sourcePictures=ids.map(standAlone);
  for(const selector of sourcePictures) await until(()=>evaluate('Boolean('+ui(selector)+')'),'paint '+selector);
  const baseline=await positions(sourcePictures);
  const before=findImages(await current()).map(({drawingId,width,height,anchor,rotation,crop})=>({drawingId,width,height,anchor,rotation,crop}));
  assert.equal(before.length,3);
  await enter();
  await until(()=>evaluate('Boolean('+ui(selected('970'))+')'),'the eligible floating shapes are select targets');
  await mouseClick(selected('970'));
  await plusClick(selected('971'));
  await plusClick(selected('972'));
  await until(()=>evaluate('Boolean('+ui(editable+'[aria-selected="true"]')+' && '+ui(action('组合'))+')'),'all three selected objects show native Group action');
  assert.deepEqual(await evaluate('Array.from(document.querySelectorAll("[data-word-group-selected]"),node=>node.dataset.wordGroupMember).sort()'),ids);
  await shot('docx-97-three-native-group-members-selected');
  await hit('group two shapes and a cropped picture',action('组合'));
  await until(()=>evaluate('Boolean('+ui(paper+' '+groupInside)+')'),'the native DrawingML group is rendered');
  const grouped=findImages(await current());
  assert.equal(grouped.length,1);
  assert.equal(grouped[0].drawingKind,'shape-group');
  const groupId=grouped[0].drawingId;
  const child=id=>paper+' '+groupInside+' [data-diagram-model="'+id+'"]';
  near(baseline,await positions(ids.map(child)));
  const arrowOutline=child('971')+' .word-native-shape-outline path[stroke-width="19050"]';
  assert.ok(await evaluate('Boolean('+ui(arrowOutline)+')'),'the rotated arrow retains its native outline');
  const content=grouped[0].group.items[0].items;
  assert.equal(content.find(item=>item.modelId==='971').rotation,15);
  assert.deepEqual(content.find(item=>item.modelId==='972').crop,before[2].crop);
  await shot('docx-97-native-group-painted');
  await saveDocument();
  const savedGrouped=unzipSync(readFileSync(file));
  const xml=strFromU8(savedGrouped['word/document.xml']);
  assert.match(xml,/<wpg:wgp(?:\s[^>]*)?>[\s\S]*?<wpg:grpSpPr>[\s\S]*?<a:chExt[\s\S]*?<\/wpg:wgp>/u);
  assert.match(xml,/<a:srcRect l="30000" t="10000" r="5000" b="0"/u);
  assert.deepEqual(assets(savedGrouped),assets(original));
  await reopenSavedOffice(name,paper);
  near(baseline,await positions(ids.map(child)));
  assert.equal(findImages(await current())[0].drawingId,groupId);
  if(savedChecklistSamples)copyFileSync(file,join(savedChecklistSamples,'docx-native-grouping-grouped.docx'));
  passed('DOCX-E180');

  await enter();
  await until(()=>evaluate('Boolean('+ui(selected(groupId))+')'),'the reopened group can be selected');
  await mouseClick(selected(groupId));
  await hit('ungroup the native document group',action('取消组合'));
  await until(()=>evaluate('!'+ui(paper+' '+groupInside)+' && Boolean('+ui(standAlone('972'))+')'),'the native children return as independent floating drawings');
  near(baseline,await positions(sourcePictures));
  assert.deepEqual(findImages(await current()).map(({drawingId,width,height,anchor,rotation,crop})=>({
    drawingId,width,height,horizontal:anchor.horizontal,vertical:anchor.vertical,rotation,crop,
  })),before.map(({drawingId,width,height,anchor,rotation,crop})=>({
    drawingId,width,height,horizontal:anchor.horizontal,vertical:anchor.vertical,rotation,crop,
  })));
  await saveDocument();
  const ungrouped=unzipSync(readFileSync(file));
  const separate=strFromU8(ungrouped['word/document.xml']);
  assert.doesNotMatch(separate,/<wpg:wgp/u);
  assert.equal(separate.match(/<wp:anchor\s/gu).length,3);
  assert.match(separate,/wp:docPr id="970"/u);assert.match(separate,/wp:docPr id="971"/u);assert.match(separate,/wp:docPr id="972"/u);
  // Stand-alone text shapes use wp:docPr. The image must keep its own
  // pic:nvPicPr/pic:cNvPr in addition to the non-visual anchor properties.
  const {parseOoxmlXml,findOoxmlElements,getOoxmlAttribute}=await import(join(tree,'node_modules/@mokrew/document/dist/opc/ooxml/xmlAst.js'));
  const {OOXML_NAMESPACE:ns}=await import(join(tree,'node_modules/@mokrew/document/dist/opc/ooxml/namespaces.js'));
  const root=parseOoxmlXml(separate,'word/document.xml');
  assert.equal(findOoxmlElements(root,ns.wordprocessingShape,'cNvPr').length,0);
  assert.equal(findOoxmlElements(root,ns.wordprocessingGroup,'cNvPr').length,0);
  const picture=findOoxmlElements(root,ns.picture,'nvPicPr');
  assert.equal(picture.length,1);
  const identities=findOoxmlElements(picture[0],ns.picture,'cNvPr');
  assert.equal(identities.length,1);assert.equal(getOoxmlAttribute(identities[0],undefined,'id'),'972');
  assert.equal(getOoxmlAttribute(identities[0],undefined,'name'),'crop-source.png');
  assert.match(separate,/Unselected body text remains independent/u);
  assert.deepEqual(assets(ungrouped),assets(original));
  await reopenSavedOffice(name,paper);
  near(baseline,await positions(sourcePictures));
  await shot('docx-97-native-ungroup-reopened');
  if(savedChecklistSamples)copyFileSync(file,join(savedChecklistSamples,'docx-native-grouping-ungrouped.docx'));
  passed('DOCX-E181');
  await toggleMax(false);
  await resize(1280,900);
}
