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
import { tablePaint, tablePatterns, tableTemplates, type TablePaint } from '@mokrew/docx-shared/table-designs';
import { button, element, input } from '@mokrew/workbench/ui/elements';
import { itemAt, solidColor, type Fields } from '@mokrew/contracts/field-values';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';

const tones=['#000000','#497AB7','#BA4C49','#86AB4B','#78599A','#399FBE','#ED8A42'];
const names=['简明网格','横线','首列','隔列','彩色表头','隔行','表头与隔列','矩阵','浅色表头','浅色隔行','首行与首列','明细'];
const en=['Grid','Rules','First column','Columns','Header','Banded rows','Banded columns','Matrix','Tinted header','Tinted rows','Heading and key','Ledger'];

function preview(paint:TablePaint,cells?:string[][]) {
  const table=element('span','word-insert-table-preview');
  table.setAttribute('aria-hidden','true');
  const {rows,columns,edge,cell}=tablePaint(paint);
  const width=cells?.[0]?.length??4;
  table.style.gridTemplateColumns='repeat('+width+',minmax(0,1fr))';
  table.style.borderColor=paint.accent;
  table.style.color=edge;
  for(let r=0;r<(cells?.length??5);r++)for(let c=0;c<width;c++){
    const {fill,color,bold}=cell(r,c);
    const box=element('span');
    box.style.backgroundColor=fill;
    if(c&&columns)box.style.borderInlineStart='1px solid';
    if(r&&rows)box.style.borderBlockStart='1px solid';
    const line=element('span','',cells?.[r]?.[c]??'');
    if(cells)Object.assign(line.style,{color,fontWeight:bold?'bold':'normal'});
    else Object.assign(line.style,{backgroundColor:color,height:'1px',width:bold?'68%':'54%'});
    box.append(line);table.append(box);
  }
  return table;
}

export function insertTableGallery(tools:OfficeTools,palette:Fields,insert:(rows:number,columns:number,options:Fields)=>void) {
  const root=element('div','word-insert-table-gallery');
  const header=element('div','word-insert-table-header');
  const label=tools.label(['主题颜色','Theme colors']);
  header.setAttribute('role','group');header.setAttribute('aria-label',label);
  header.append(element('span','',label));
  const styles=element('div','word-insert-table-styles');
  const colors=tones.map((fallback,i)=>solidColor(palette[i?'accent'+i:'dk1'])||fallback);
  const custom=button(tools.label(['自定义颜色','Custom color']),()=>{
    editor.hidden=false;
    color.value=value.value=selected||itemAt(colors, 1);
    update();
    value.focus();value.select();
  });
  custom.textContent='＋';
  let selected='';
  const choices=colors.map((color,i)=>{
    const swatch=button(tools.label(i?['强调色 '+i,'Accent '+i]:['深色 1','Dark 1']),()=>choose(color));
    swatch.dataset.tableAccent=color;swatch.title=color;
    swatch.textContent='';swatch.style.backgroundColor=color;
    return swatch;
  });
  header.append(...choices,custom);
  const editor=element('div','word-insert-table-custom');
  editor.hidden=true;
  const color=input(label,'','color');
  const value=input(tools.label(['十六进制颜色','Hex color']));
  value.maxLength=7;
  const done=button(tools.label(['确定','OK']),()=>choose(color.value.toUpperCase()));
  const cancel=button(tools.label(['取消','Cancel']),()=>{editor.hidden=true;custom.focus()});
  const update=()=>{
    done.disabled=!/^#?[0-9a-f]{6}$/i.test(value.value);
    if(!done.disabled)color.value='#'+value.value.slice(-6);
  };
  value.oninput=update;
  color.oninput=()=>{value.value=color.value.toUpperCase();update()};
  editor.addEventListener('keydown',e=>{
    if(e.isComposing||!['Enter','Escape'].includes(e.key))return;
    e.stopPropagation();e.preventDefault();
    (e.key==='Enter'?done:cancel).click();
  });
  editor.append(color,value,cancel,done);
  const choose=(accent:string)=>{
    editor.hidden=true;selected=accent;
    choices.forEach(b=>b.setAttribute('aria-pressed',String(b.dataset.tableAccent===accent)));
    custom.style.borderColor=accent;
    styles.replaceChildren(...tablePatterns.map((pattern,i)=>{
      const design={pattern,accent:accent||itemAt(colors, Math.floor(i/4))};
      const label=tools.label([itemAt(names, i),itemAt(en, i)]);
      const tile=button(label,()=>insert(5,4,{design}));
      tile.title=label;tile.dataset.tablePattern=pattern;
      tile.replaceChildren(preview(design));
      return tile;
    }));
    styles.scrollTop=0;
  };
  choose('');
  const contents=button(tools.label(['插入内容型表格','Insert a table template']),()=>{
    const tabs=element('div','word-insert-template-tabs');
    const gallery=element('div','word-insert-table-templates');
    const categories=[tools.label(['推荐','Recommended']),...new Set(tableTemplates.map(t=>t.category))];
    const apply=(i:number)=>{
      [...tabs.children].forEach((b,j)=>b.setAttribute('aria-pressed',String(j===i)));
      gallery.replaceChildren(...tableTemplates.filter(t=>!i||t.category===categories[i]).map(t=>{
        const tile=button(t.title,()=>insert(t.cells.length,itemAt(t.cells, 0).length,{contentTemplate:t.id}));
        tile.dataset.tableTemplate=t.id;
        tile.replaceChildren(preview(t,t.cells),element('span','',t.title));
        return tile;
      }));
      gallery.scrollTop=0;
    };
    categories.forEach((label,i)=>tabs.append(button(label,()=>apply(i))));
    const back=button(tools.label(['返回表格样式','Back to table styles']),()=>{
      root.replaceChildren(header,editor,styles,contents);contents.focus();
    });
    root.replaceChildren(tabs,gallery,back);
    apply(0);tabs.querySelector('button')?.focus();
  },undefined,'word-table-picker-more');
  root.append(header,editor,styles,contents);
  return root;
}
