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
import { cloneWordElement } from '../../word-dom.js';
import { itemAt } from '@mokrew/contracts/field-values';
import { element } from '@mokrew/workbench/ui/elements';
import type { Fields } from '@mokrew/contracts/field-values';

const graphemes = new Intl.Segmenter(undefined, { granularity: 'grapheme' });
const words=new Intl.Segmenter(undefined,{granularity:'word'});

// Keep real text in the editable DOM. Scale each word from its logical start,
// and reserve its painted advance before resolving tabs or measuring lines.
export function scaleWordText(span:HTMLElement,percent:number) {
  if(!Number.isFinite(percent)||percent<1||percent>600||percent===100)return;
  const walker=document.createTreeWalker(span,NodeFilter.SHOW_TEXT);
  const nodes:Text[]=[];
  for(let node=walker.nextNode();node;node=walker.nextNode())if(node instanceof Text)nodes.push(node);
  for(const node of nodes){
    const fragments=document.createDocumentFragment();
    for(const {segment} of words.segment(node.data)){
      if(/[\t\r\n]/u.test(segment)){
        fragments.append(segment);
        continue;
      }
      const part=element('span','word-scaled-text',segment);
      part.dataset.wordScale=String(percent);
      part.style.display='inline-block';
      part.style.whiteSpace='pre';
      part.style.textIndent='0';
      part.style.transform='scaleX('+(percent/100)+')';
      part.style.textDecoration='inherit';
      fragments.append(part);
    }
    node.replaceWith(fragments);
  }
}

export function fitWordText(span:HTMLElement,width:number,group:string) {
  if(!(width>0)||!span.textContent||/[\t\r\n]/u.test(span.textContent))return;
  const part=element('span','word-scaled-text');
  part.dataset.wordScale='100';
  part.dataset.fitWidth=String(width);
  if(group)part.dataset.fitGroup=group;
  Object.assign(part.style,{display:'inline-block',whiteSpace:'pre',textIndent:'0',textDecoration:'inherit'});
  part.append(...Array.from(span.childNodes));
  span.append(part);
}

export function measureScaledWordText(nodes:HTMLElement[]){
  // A fitText id spans adjacent differently formatted runs in the same paragraph.
  // Measure the untransformed advances once and give every member the same scale.
  let group:{id:string;parent:Element|null;width:number;target:number}|undefined;
  const chunks=nodes.map(node=>{
    const style=getComputedStyle(node),width=parseFloat(style.width);
    const id=node.dataset.fitGroup??'',target=Number(node.dataset.fitWidth)*4/3;
    if(target>0){
      const parent=node.closest('p');
      if(!id||group?.id!==id||group.parent!==parent||group.target!==target)group={id,parent,width:0,target};
      group.width+=width;
    }else group=undefined;
    return {node,rtl:style.direction==='rtl',width,group};
  });
  for(const {node,rtl,width,group} of chunks){
    const ratio=group&&group.width>0?group.target/group.width:Number(node.dataset.wordScale)/100;
    const advance=width*(ratio-1);
    if(!Number.isFinite(advance))continue;
    if(group)node.style.transform='scaleX('+ratio+')';
    node.style.transformOrigin=rtl?'right center':'left center';
    node.style.marginInlineEnd=advance+'px';
  }
}
const brackets = new Map([
  ['none', ['','']], ['round',['(',')']], ['square',['[',']']], ['angle',['〈','〉']], ['curly',['{','}']],
]);

export function paintWordEastAsianLayout(node: HTMLElement, layout: Fields, verticalParagraph: boolean, turnedGlyphs: boolean): void {
  const content = node.textContent;
  if (!content || /[\t\r\n]/u.test(content)) return;
  if (layout.combine === true) {
    const split = [...graphemes.segment(content)];
    if (split.length < 2) return;
    const middle = itemAt(split, Math.ceil(split.length / 2)).index;
    const text = element('span','word-east-combined-lines');
    text.append(element('span','',content.slice(0,middle)), element('span','',content.slice(middle)));
    const [left,right] = brackets.get(String(layout.combineBrackets)) ?? ['',''];
    node.dataset.wordEastCombine = String(layout.combineBrackets || 'none');
    node.style.setProperty('--word-east-bracket-left', JSON.stringify(left));
    node.style.setProperty('--word-east-bracket-right', JSON.stringify(right));
    node.replaceChildren(text);
  } else if (layout.vertical === true) {
    node.dataset.wordEastVertical = layout.verticalCompress === true ? 'compress' : 'normal';
    if (verticalParagraph) node.dataset.wordEastVerticalInColumn = '';
    if (layout.verticalCompress === true) {
      const text = element('span','word-east-compressed-content',content);
      const characters = [...graphemes.segment(content)].length;
      text.style.setProperty('--word-east-compress',String(Math.min(1,1.2 / characters)));
      node.replaceChildren(text);
    }
  } else if (turnedGlyphs) {
    const pieces: Node[] = [];
    for (const { segment } of graphemes.segment(content)) {
      const previous = pieces.at(-1);
      if (/[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}\p{Script=Bopomofo}]/u.test(segment)) {
        pieces.push(element('span', 'word-east-turned-glyph', segment));
      } else if (previous instanceof Text) previous.appendData(segment);
      else pieces.push(document.createTextNode(segment));
    }
    if (pieces.some(piece => piece instanceof HTMLElement)) node.replaceChildren(...pieces);
  }
}

export type WordCombinedRun={node:HTMLElement;layout:Fields;size:number};

// Split at the grapheme midpoint of the whole group, never at a change
// of style. Move the original spans so selections still use real text.
export function paintWordCombinedRuns(runs:WordCombinedRun[]):void {
  for(let i=0;i<runs.length;){
    const first=itemAt(runs, i);
    let end=i+1;
    while(end<runs.length && itemAt(runs, end).layout.id===first.layout.id
      && itemAt(runs, end-1).node.nextSibling===itemAt(runs, end).node)end++;
    const group=runs.slice(i,end);
    i=end;
    if(group.length===1){
      paintWordEastAsianLayout(first.node,first.layout,false,false);
      continue;
    }
    const parts=group.map(run=>run.node.textContent??'');
    const content=parts.join('');
    const container=element('span','word-east-group',content);
    paintWordEastAsianLayout(container,first.layout,false,false);
    const [top,bottom]=container.querySelectorAll<HTMLElement>('.word-east-combined-lines > span');
    if(!top || !bottom)continue;
    let remaining=top.textContent?.length??0;
    top.replaceChildren();bottom.replaceChildren();
    container.style.fontSize=group.reduce((size,run)=>Math.max(size,run.size),0)+'pt';
    first.node.before(container);
    for(const [index,{node}] of group.entries()){
      const value=itemAt(parts, index);
      if(remaining>0 && remaining<value.length){
        const tail=cloneWordElement(node, HTMLElement);
        node.textContent=value.slice(0,remaining);
        tail.textContent=value.slice(remaining);
        top.append(node);bottom.append(tail);
      }else (remaining>0?top:bottom).append(node);
      remaining-=value.length;
    }
  }
}

export function paintWordDropCaps(nodes: readonly HTMLElement[]): Set<HTMLElement> {
  const attached = new Set<HTMLElement>();
  for (const [index, paragraph] of nodes.entries()) {
    const variant = paragraph.dataset.wordDropCap;
    const following = nodes[index+1];
    if (!variant || !following || following.tagName !== 'P' || following.dataset.wordDropCap) continue;
    const lines = Math.max(1, Number(paragraph.dataset.wordDropCapLines) || 1);
    const frame = element('span','word-drop-cap');
    const letter = element('span','word-drop-letter');
    for (const child of paragraph.childNodes) letter.append(child.cloneNode(true));
    frame.dataset.wordDropCapVariant = variant;
    frame.dataset.wordInlineLength = '0';
    frame.style.setProperty('--word-drop-lines',String(lines));
    frame.style.setProperty('--word-drop-spacing',(Number(paragraph.dataset.wordDropCapSpacing) || 0) + 'pt');
    if (following.dataset.wordLineRule === 'exact' && following.style.lineHeight) {
      frame.style.setProperty('--word-drop-line',following.style.lineHeight);
    }
    frame.append(letter);
    following.classList.add('word-drop-cap-host');
    following.prepend(frame);
    attached.add(paragraph);
  }
  return attached;
}

// Some fonts provide no half-width punctuation features. Measure the shaped
// advance first so a font that already trimmed the mark is never trimmed twice.
export function trimWordLineStarts(marks:HTMLElement[]) {
  for (const mark of marks) mark.style.removeProperty('margin-inline-start');
  const before=new Range();
  for (const mark of marks) {
    const paragraph=mark.closest('p');
    if (!paragraph) continue;
    const rect=mark.getBoundingClientRect();
    const vertical=getComputedStyle(paragraph).writingMode!=='horizontal-tb';
    const page=mark.closest<HTMLElement>('.office-page');
    const scale=page?.offsetWidth?page.getBoundingClientRect().width/page.offsetWidth:1;
    const em=parseFloat(getComputedStyle(mark).fontSize)*scale;
    if ((vertical?rect.height:rect.width)<em*.75) continue;
    before.selectNodeContents(paragraph);
    before.setEndBefore(mark);
    const boxes=before.getClientRects(),last=boxes[boxes.length-1];
    if (!last || (vertical ? last.left>=rect.right || last.right<=rect.left : last.bottom<=rect.top)) {
      mark.style.marginInlineStart='-.5ic';
    }
  }
}
