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
import { coverDesigns } from '@mokrew/docx-shared/cover-pages';
import { button, element } from '@mokrew/workbench/ui/elements';
import { type Fields, numeric, records, solidColor, stringValue } from '@mokrew/contracts/field-values';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';

function preview(design:(typeof coverDesigns)[number]){
  const page=element('span','word-cover-preview');
  page.setAttribute('aria-hidden','true');
  for(const {shape,x,y,w,h,color} of design.art){
    const mark=element('span');
    mark.dataset.coverPaint=shape;
    Object.assign(mark.style,{left:x/5.2+'%',top:y/7.2+'%',width:w/5.2+'%',height:h/7.2+'%',backgroundColor:'#'+color});
    page.append(mark);
  }
  for(const line of design.lines){
    const text=element('span','word-cover-preview-text',line.text);
    Object.assign(text.style,{left:line.x/5.2+'%',top:line.y/7.2+'%',fontSize:line.size/5.2+'cqw',
      fontWeight:line===design.lines[0]?'700':'400',color:'#'+line.color,writingMode:line.vertical?'vertical-rl':'horizontal-tb'});
    page.append(text);
  }
  return page;
}

export function wordCoverGallery(tools:OfficeTools, covers:Fields[], hasCover:boolean, reason:string) {
  const gallery=tools.action(['封面选项','Cover options'],'chevron-down',anchor=>{
    const panel=element('div','menu word-style-gallery word-cover-gallery');
    panel.style.inlineSize='min(330px,86vw)';
    panel.setAttribute('role','dialog');
    panel.setAttribute('aria-label',tools.label(['本地封面','Local covers']));
    const categories=new Map<string,HTMLElement>();
    const library=element('div','word-cover-library');
    library.tabIndex=0;
    library.setAttribute('aria-label',tools.label(['封面模板','Cover templates']));
    const section=(category:string)=>{
      let tiles=categories.get(category);
      if(!tiles){
        tiles=element('div','word-style-gallery-tiles');
        tiles.style.cssText='grid-auto-rows:146px;max-block-size:none;overflow:visible';
        categories.set(category,tiles);
        library.append(element('div','word-style-gallery-mixed',category),tiles);
      }
      return tiles;
    };
    const select=(change:Fields)=>{
      tools.app.popups.close();
      tools.app.act(()=>tools.dispatch({kind:'word.insertCoverPage',...change}));
    };
    const operation=tools.label(hasCover?['替换现有封面','Replace current cover']:['插入到正文之前','Insert before document body']);
    panel.append(element('strong','word-style-gallery-sample',operation),library);
    for(const cover of covers){
      const category=stringValue(cover.category)||tools.label(['本地封面','Local covers']);
      const tiles=section(category);
      const name=stringValue(cover.name);
      const tile=button(name,()=>select({entryId:cover.id}));
      tile.dataset.wordCover=stringValue(cover.id);
      tile.title=name;
      const page=element('span');
      page.style.cssText='display:flex;box-sizing:border-box;flex-direction:column;justify-content:center;gap:5px;inline-size:80px;max-inline-size:100%;block-size:110px;margin:2px auto 4px;padding:6px;overflow:hidden;white-space:normal;background:white;color:black;border:1px solid var(--line)';
      for(const block of records(cover.blocks).slice(0,10)){
        const text=stringValue(block.text).trim();
        if(!text)continue;
        const line=element('span','',text);
        line.style.lineHeight='1.16';
        const run=records(block.runs).find(r=>stringValue(r.text).trim());
        line.style.fontSize=Math.min(11,Math.max(5,numeric(run?.fontSize)*0.35))+'px';
        if(run?.bold)line.style.fontWeight='bold';
        const ink=solidColor(run?.color);
        if(ink)line.style.color=ink;
        page.append(line);
      }
      tile.replaceChildren(page,element('span','word-style-gallery-sample',name));
      tiles.append(tile);
    }
    for(const design of coverDesigns){
      const tile=button(design.name,()=>select({template:design.id}));
      tile.dataset.wordCoverTemplate=design.id;
      tile.title=design.name;
      tile.replaceChildren(preview(design),element('span','word-style-gallery-sample',design.name));
      section(design.category).append(tile);
    }
    const remove=button(tools.label(['删除封面页','Remove cover page']),()=>select({remove:true}));
    remove.disabled=!hasCover;
    if(remove.disabled)remove.dataset.hint=remove.title=tools.label(['当前文档尚未插入封面','No cover is currently inserted']);
    panel.append(remove);
    gallery.setAttribute('aria-expanded','true');
    tools.app.popups.open(anchor.getBoundingClientRect(),panel,true,false,'bottom',()=>gallery.setAttribute('aria-expanded','false'));
  },{compact:true,disabled:!!reason});
  if(reason){
    gallery.dataset.hint=gallery.title=reason;
    gallery.setAttribute('aria-description',reason);
  }
  return gallery;
}
