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
import { either, finite, list, optional, reader, shape, text } from '@mokrew/contracts/response-checks';
import { itemAt } from '@mokrew/contracts/field-values';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';
import { button, element } from '@mokrew/workbench/ui/elements';
import type { Fields } from '@mokrew/contracts/field-values';

const sampleStyle=shape({
  backgroundColor: optional(text), color: optional(text), fontWeight: optional(either(text,finite)),
  fontStyle: optional(text), borderBottom: optional(text), borderTop: optional(text),
});
const readSamples=reader(list(shape({cells:list(shape({value:text,style:optional(sampleStyle)}))})), 'table sample');

const families=[['Light',21],['Medium',28],['Dark',11]] as const;
const entries=families.flatMap(([family,count])=>Array.from({length:count},(_,i)=>({
  family,name:'TableStyle'+family+(i+1),accent:i%7,variant:Math.floor(i/7),
})));
const neutral='#292929';

function tableTiles(style:Fields,colors:string[]){
  const color=(i:number)=>i===0?neutral:itemAt(colors, i-1);
  const swatch=(entry:typeof entries[number],press:(name:string)=>void)=>{
    const {family,variant,accent,name}=entry;
    const item=button(name,()=>press(name),undefined,'sheet-table-sample');
    item.dataset.variant=family+'-'+variant;
    item.dataset.hint=name;
    item.title=name;
    item.style.setProperty('--table-accent',color(accent));
    item.setAttribute('aria-pressed',String(name===style.name));
    item.replaceChildren(...Array.from({length:20},()=>element('i')));
    return item;
  };
  return {color,swatch};
}

export function tableStyleGallery(tools:OfficeTools,anchor:HTMLElement,style:Fields,colors:string[],apply:(name:string)=>void){
  const panel=element('div','menu sheet-table-gallery');
  panel.setAttribute('role','dialog');
  panel.ariaLabel=tools.label(['表格样式','Table styles']);
  const labels={Light:tools.label(['浅色','Light']),Medium:tools.label(['中等深浅','Medium']),Dark:tools.label(['深色','Dark'])};
  const {swatch}=tableTiles(style,colors);
  const choose=(name:string)=>{tools.app.popups.closeAll();apply(name)};
  for(const [group] of families){
    const samples=element('div','sheet-table-family');
    samples.setAttribute('role','group');samples.ariaLabel=labels[group];
    for(const entry of entries)if(entry.family===group)samples.append(swatch(entry,choose));
    panel.append(element('strong','',labels[group]),samples);
  }
  tools.app.popups.open(anchor.getBoundingClientRect(),panel);
}

export function tableStyleTools(tools:OfficeTools, style:Fields, colors:string[],
  sample:(name:string)=>Promise<Fields>, apply:(name:string|null)=>void, more:HTMLButtonElement) {
  const label=(cn:string,en:string)=>tools.label([cn,en]);
  const current=entries.find(entry=>entry.name===style.name);
  const {color,swatch}=tableTiles(style,colors);
  const clear=(press:(name:null)=>void)=>{
    const title=label('无表格样式','No table style');
    const item=button(title,()=>press(null),undefined,'sheet-table-sample');
    item.dataset.hint=item.title=title;
    item.dataset.variant='clear';
    item.setAttribute('aria-pressed',String(!style.name));
    item.replaceChildren(...Array.from({length:20},()=>element('i')));
    return item;
  };

  const strip=element('div','sheet-table-strip-tools');
  const visible=current?.accent??1;
  const tiles=entries.filter(e=>e.accent===visible).slice(0,8);
  if(current&&!tiles.includes(current))tiles[tiles.length-1]=current;
  for(const [index,entry] of tiles.entries()){
    if(index===4)strip.append(clear(apply));
    strip.append(swatch(entry,apply));
  }
  const arrow=tools.action(['表格样式','Table styles'],'chevrons-down',anchor=>{
    const panel=element('div','menu sheet-table-catalog');
    panel.setAttribute('role','dialog');
    panel.ariaLabel=label('表格样式','Table styles');
    const preview=element('table','sheet-table-style-preview');
    const caption=element('caption');
    const body=element('tbody');
    preview.append(caption,body);
    let ticket=0;
    const show=async(name:string)=>{
      const turn=++ticket;
      try {
        const result=await sample(name);
        if(!panel.isConnected||ticket!==turn)return;
        caption.textContent=name;
        const rows=readSamples(result.rows??[]);
        body.replaceChildren(...rows.map(row=>{
          const tr=element('tr');
          for(const cell of row.cells){
            const td=element('td','',cell.value);
            for(const prop of ['backgroundColor','color','fontWeight','fontStyle','borderBottom','borderTop'] as const){
              const value=cell.style?.[prop];
              if(value)td.style[prop]=String(value);
            }
            tr.append(td);
          }
          return tr;
        }));
      }catch(error){
        if(!panel.isConnected||ticket!==turn)return;
        body.replaceChildren();
        caption.textContent=String(error);
      }
    };
    const select=(name:string|null)=>{
      tools.app.popups.closeAll();
      apply(name);
    };
    const palette=element('div','sheet-table-palette');
    palette.append(element('span','',label('主题颜色','Theme colors')));
    const grid=element('div','sheet-table-swatches');
    const themes=Array.from({length:7},(_,i)=>{
      const control=button(i?label('强调色 '+i,'Accent '+i):label('黑色','Black'),()=>{
        render(i);
        grid.scrollTop=0;
      });
      control.replaceChildren();
      control.style.backgroundColor=color(i);
      return control;
    });
    palette.append(...themes);
    const render=(i:number)=>{
      themes.forEach((b,index)=>b.setAttribute('aria-pressed',String(index===i)));
      const sorted=[...entries.filter(e=>e.accent===i),...entries.filter(e=>e.accent!==i)];
      const items=sorted.map(entry=>{
        const tile=swatch(entry,select);
        tile.onfocus=tile.onpointerenter=()=>void show(entry.name);
        return tile;
      });
      items.splice(4,0,clear(select));
      grid.replaceChildren(...items);
      const first=sorted.find(entry=>entry===current&&entry.accent===i)??itemAt(sorted, 0);
      void show(first.name);
    };
    const extras=element('div','sheet-table-more');
    extras.append(button(label('清除样式','Clear style'),()=>select(null)),button(label('更多表格样式','More table styles'),()=>{
      tools.app.popups.closeAll();
      more.click();
    }));
    panel.append(element('strong','',panel.ariaLabel),palette,grid,preview,extras);
    tools.app.popups.open(anchor,panel);
    render(visible);
  },{compact:true});
  arrow.setAttribute('aria-haspopup','dialog');
  strip.append(arrow);
  return strip;
}
