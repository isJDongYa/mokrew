import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';
import { button, element } from '@mokrew/workbench/ui/elements';
import { type Fields, numeric, records, solidColor, stringValue } from '@mokrew/contracts/field-values';

// Read the document's own glossary. A tile names an existing entry, not a copy
// of its runs: the normal cover-page command imports the original relationships.
export function wordCoverGallery(tools:OfficeTools, covers:Fields[], hasCover:boolean, reason:string) {
  const gallery=tools.action(['封面选项','Cover options'],'chevron-down',anchor=>{
    const panel=element('div','menu word-style-gallery word-cover-gallery');
    panel.style.inlineSize='min(330px,86vw)';
    panel.setAttribute('role','dialog');
    panel.setAttribute('aria-label',tools.label(['本地封面','Local covers']));
    const categories=new Map<string,HTMLElement>();
    const select=(change:Fields)=>{
      tools.app.popups.close();
      tools.app.act(()=>tools.dispatch({kind:'word.insertCoverPage',...change}));
    };
    const operation=tools.label(hasCover?['替换现有封面','Replace current cover']:['插入到正文之前','Insert before document body']);
    panel.append(element('strong','word-style-gallery-sample',operation));
    for(const cover of covers){
      const category=stringValue(cover.category)||tools.label(['本地封面','Local covers']);
      let tiles=categories.get(category);
      if(!tiles){
        tiles=element('div','word-style-gallery-tiles');
        tiles.style.cssText='grid-auto-rows:146px;max-block-size:none;overflow:visible';
        categories.set(category,tiles);
        panel.append(element('span','word-style-gallery-mixed',category),tiles);
      }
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
