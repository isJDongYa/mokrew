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
import type { WordTools } from './word-tools.js';
import { resolveWordThemeColor, type WordThemeColors } from '@mokrew/docx-shared/theme-tone';
import { tableStylePresets, standardTablePresets, otherTablePresets } from './word-table-presets.js';
import { button, element, input } from '@mokrew/workbench/ui/elements';
import { itemAt, isList, type Fields, numeric, object, records, solidColor, stringValue } from '@mokrew/contracts/field-values';

type Paint = { fill?: string; edge?: string };
const child = (node:unknown, name:string) => records(object(node).children).find(n=>n.name===name);
const attr = (node:unknown, name:string) => records(object(node).attributes).find(n=>n.name===name)?.value;

// The style's stored RGB can still describe the previous document theme.
function surface(properties:Fields, colors:WordThemeColors):Paint {
  const ink = (node:unknown, field:'fill'|'color') => {
    const token = field === 'fill' ? 'themeFill' : 'themeColor';
    const prefix = field === 'fill' ? 'themeFill' : 'theme';
    const resolved = resolveWordThemeColor(colors,stringValue(attr(node,token)),
      stringValue(attr(node,prefix+'Tint')),stringValue(attr(node,prefix+'Shade')));
    return solidColor(resolved ?? attr(node,field));
  };
  const fill = child(properties.cell,'shd') ?? child(properties.table,'shd');
  const borders = child(properties.cell,'tcBorders') ?? child(properties.table,'tblBorders');
  const line = child(borders,'bottom') ?? child(borders,'insideH') ?? child(borders,'top');
  const color = ink(fill,attr(fill,'val')==='solid'?'color':'fill');
  const edge = ink(line,'color');
  return {...(color ? {fill:color} : {}), ...(edge ? {edge} : {})};
}

function tablePaint(style:Fields, look:Fields, colors:WordThemeColors) {
  const resolved = object(style.computed);
  const conditions = new Map(records(resolved.conditions).map(c=>[c.type,surface(object(c.computed),colors)]));
  const base = {...surface(resolved,colors), ...conditions.get('wholeTable')};
  const band = (name:string) => numeric(Number(attr(child(resolved.table,name),'val'))) || 1;
  const rowBand = band('tblStyleRowBandSize'), columnBand = band('tblStyleColBandSize');
  return (row:number, col:number, lastRow:boolean, lastCol:boolean, rowLook:Fields=look) => {
    const cell = {...base};
    const apply = (key:string) => Object.assign(cell,conditions.get(key));
    const r = row - Number(!!rowLook.firstRow), c = col - Number(!!rowLook.firstColumn);
    if (rowLook.horizontalBanding && r>=0) apply(Math.floor(r/rowBand)%2 ? 'band2Horz' : 'band1Horz');
    if (rowLook.verticalBanding && c>=0) apply(Math.floor(c/columnBand)%2 ? 'band2Vert' : 'band1Vert');
    if (rowLook.firstColumn && col===0) apply('firstCol');
    if (rowLook.lastColumn && lastCol) apply('lastCol');
    if (rowLook.firstRow && row===0) apply('firstRow');
    if (rowLook.lastRow && lastRow) apply('lastRow');
    if (rowLook.firstRow && rowLook.firstColumn && row===0 && col===0) apply('nwCell');
    if (rowLook.firstRow && rowLook.lastColumn && row===0 && lastCol) apply('neCell');
    if (rowLook.lastRow && rowLook.firstColumn && lastRow && col===0) apply('swCell');
    if (rowLook.lastRow && rowLook.lastColumn && lastRow && lastCol) apply('seCell');
    return cell;
  };
}

export function wordTableStyleGallery(tools:WordTools, word:Fields, table:Fields, readOnly:boolean) {
  const styles = records(object(word.styleSheet).styles).filter(s=>s.type==='table' && s.id);
  const quick = element('div','word-quick-styles word-table-gallery');
  const look = object(table.look);
  const theme = object(word.themePalette);
  const colors = {authored:theme.authored===true, palette:object(theme.palette), mappings:object(theme.mappings)};
  const accentInk = (index:number) => {
    const token=index?'accent'+index:'dk1';
    return solidColor(resolveWordThemeColor(colors,token) ?? colors.palette[token]);
  };
  const set = (styleId:string|null) => ({kind:'word.setTableProperties' as const,tableId:stringValue(table.id),properties:{styleId}});
  const restores:(()=>void)[] = [];
  let owner:HTMLElement|undefined;
  let origin:Element|null=null;
  const reset = () => {
    restores.splice(0).forEach(restore=>restore());
    owner=undefined;
  };
  const preview = (tile:HTMLElement, paint:ReturnType<typeof tablePaint>) => {
    if (owner===tile || readOnly) return;
    reset();
    const pane=quick.closest('.document-pane')??origin;
    if (!pane?.isConnected) return;
    owner=tile;
    const rows = records(table.rows);
    const cells = new Map<string,{cell:Fields; paint:Paint}>();
    rows.forEach((row,y)=>{
      const items=records(row.cells);
      const exception = object(row.rowExceptionProperties).look;
      const rowLook = exception ? object(exception) : undefined;
      items.forEach((cell,x)=>{
        const col=numeric(cell.gridColumnIndex);
        const last=isList(table.columnWidths) && table.columnWidths.length
          ? col + (numeric(cell.colSpan) || 1) === table.columnWidths.length
          : x===items.length-1 && !row.gridAfter;
        cells.set(stringValue(cell.id),{cell,paint:paint(y,col,y===rows.length-1,last,rowLook)});
      });
    });
    const selector='table[data-word-table="'+CSS.escape(stringValue(table.id))+'"] [data-word-cell]';
    for (const node of pane.querySelectorAll<HTMLElement>(selector)) {
      const part=cells.get(node.dataset.wordCell ?? '');
      if (!part) continue;
      const direct=object(part.cell.directCellProperties);
      const fill=node.style.backgroundColor, edge=node.style.boxShadow;
      if (!direct.shading) node.style.backgroundColor=part.paint.fill||'';
      if (!direct.borders && part.paint.edge) node.style.boxShadow='inset 0 -1px '+part.paint.edge;
      node.dataset.wordTableStylePreview='';
      restores.push(()=>{
        node.style.backgroundColor=fill;
        node.style.boxShadow=edge;
        delete node.dataset.wordTableStylePreview;
      });
    }
    // Switching tools or panes can remove the tile without firing pointerleave.
    const observer=new MutationObserver(()=>{if (!tile.isConnected || !tile.getClientRects().length) reset()});
    observer.observe(pane,{childList:true,subtree:true});
    restores.push(()=>observer.disconnect());
  };
  const tile = (item:Fields, popup=false) => {
    const name=stringValue(item.name??item.id);
    const paint=tablePaint(item,look,colors);
    const control=button(name,()=>{
      reset();
      if (popup) tools.app.popups.close();
      if (item.id!==table.styleId) tools.app.act(()=>tools.dispatch(set(stringValue(item.id))));
    });
    control.disabled=readOnly;
    control.dataset.wordTableStyle=stringValue(item.id);
    control.dataset.hint=name;
    control.setAttribute('aria-pressed',String(item.id===table.styleId));
    const sample=element('span','word-table-swatch');
    sample.setAttribute('aria-hidden','true');
    for (let i=0;i<12;i++) {
      const part=element('i'), style=paint(Math.floor(i/3),i%3,i>=9,i%3===2);
      if (style.fill) part.style.backgroundColor=style.fill;
      if (style.edge) part.style.borderColor=style.edge;
      sample.append(part);
    }
    control.replaceChildren(sample,element('span','word-style-gallery-sample',name));
    for(const event of ['pointerenter','focus']) control.addEventListener(event,()=>preview(control,paint));
    for(const event of ['pointerleave','blur']) control.addEventListener(event,()=>{
      if(owner===control && (event==='blur'||control.ownerDocument.activeElement!==control))reset();
    });
    return control;
  };
  const presets = tableStylePresets(styles);
  const neutral=styles.filter(s=>!presets.accent(s));
  const shortlist=(neutral.length?neutral:styles).slice(0,12), active=styles.find(s=>s.id===table.styleId);
  if(active&&!shortlist.includes(active))shortlist[Math.min(shortlist.length,11)]=active;
  for (const style of shortlist) quick.append(tile(style));
  const more=tools.action(['全部表格样式','All table styles'],'table-properties',anchor=>{
    origin=anchor.closest('.document-pane')??origin;
    const panel=element('div','menu word-style-gallery');
    panel.style.background='rgb(from var(--raised) r g b / 1)';
    const search=input(tools.label(['筛选表格样式','Filter table styles']),'','search');
    const grid=element('div','word-style-gallery-tiles');
    const filters=element('div');
    filters.style.cssText='display:flex;gap:6px;align-items:center;justify-content:space-between';
    const categories=element('select','office-select');
    categories.setAttribute('aria-label',tools.label(['表格样式分类','Table style category']));
    for (const [value,caption] of [
      ['all',['全部','All']],['banded',['带状行或列','Banded rows or columns']],
      ['header',['标题行或首列','Header row or first column']],['plain',['基础样式','Basic styles']],
    ] as const) categories.append(new Option(tools.label(caption),value));
    const clearFilter=button(tools.label(['清除筛选','Clear filters']),()=>{
      search.value='';
      categories.value='all';
      filter();
      search.focus();
    });
    const empty=element('div','',tools.label(['没有匹配的表格样式','No matching table styles']));
    empty.setAttribute('role','status');
    filters.append(categories,clearFilter);
    panel.append(search,filters,empty,grid);
    const accepts=(item:Fields)=>{
      const types=records(object(item.computed).conditions).map(c=>stringValue(c.type));
      switch(categories.value) {
        case 'banded': return types.some(type=>/^band[12](Horz|Vert)$/u.test(type));
        case 'header': return types.includes('firstRow') || types.includes('firstCol');
        case 'plain': return !types.some(type=>type!=='wholeTable');
        default: return true;
      }
    };
    const filter=()=>{
      reset();
      const query=search.value.toLowerCase().trim();
      const matched=styles.filter(s=>accepts(s) && [s.id,s.name].some(v=>stringValue(v).toLowerCase().includes(query)));
      grid.replaceChildren(...matched.map(s=>tile(s,true)));
      empty.hidden=matched.length>0;
      clearFilter.disabled=!query && categories.value==='all';
    };
    filter();
    search.addEventListener('input',filter);
    categories.addEventListener('change',filter);
    panel.addEventListener('keydown',event=>{
      if(event.isComposing || event.altKey || event.ctrlKey || event.metaKey) return;
      const tiles=Array.from(grid.querySelectorAll('button'));
      if (!tiles.length) return;
      const at=tiles.findIndex(tile=>tile===event.target);
      let next:number;
      if (event.target===search && (event.key==='ArrowDown' || event.key==='Enter')) next=0;
      else if (at<0) return;
      else {
        const columns=getComputedStyle(grid).gridTemplateColumns.split(' ').length;
        switch(event.key) {
          case 'ArrowUp': next=at-columns; break;
          case 'ArrowDown': next=at+columns; break;
          case 'ArrowLeft': next=Math.max(0,at-1); break;
          case 'ArrowRight': next=at+1; break;
          case 'Home': next=0; break;
          case 'End': next=tiles.length-1; break;
          default: return;
        }
      }
      event.preventDefault();
      event.stopPropagation();
      if (next<0) search.focus();
      else itemAt(tiles, Math.min(next,tiles.length-1)).focus();
    });
    tools.app.popups.open(anchor.getBoundingClientRect(),panel,true,false,'bottom',reset);
    search.focus({preventScroll:true});
  },{disabled:readOnly||!styles.length});
  const gallery=tools.action(['表格样式选项','Table style options'],'chevron-down',anchor=>{
    origin=anchor.closest('.document-pane');
    const panel=element('div','menu word-table-presets');
    panel.setAttribute('role','dialog');panel.setAttribute('aria-label',tools.label(['表格样式','Table styles']));
    panel.style.cssText='width:min(454px,94vw);padding:12px;display:grid;gap:10px;max-height:min(600px,75vh);overflow:auto;background:rgb(from var(--raised) r g b / 1)';
    const theme=element('div'),flags=element('div'),standard=element('div'),other=element('div');
    for (const row of [theme,flags])row.style.cssText='display:flex;gap:8px;align-items:center;justify-content:space-between';
    theme.append(element('strong','',tools.label(['主题颜色','Theme colors'])));
    for (const grid of [standard,other])grid.style.cssText='display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:7px';
    standard.dataset.wordTableTemplates='standard';other.dataset.wordTableTemplates='other';
    const styleId=stringValue(table.styleId);
    let accent=presets.accent(active);
    const choices=[
      ['firstRow',['首行','First row']],['firstColumn',['首列','First column']],
      ['horizontalBanding',['隔行','Banded rows']],['verticalBanding',['隔列','Banded columns']],
      ['lastRow',['末行','Last row']],['lastColumn',['末列','Last column']],
    ] as const;
    const draft={firstRow:!!look.firstRow,firstColumn:!!look.firstColumn,lastRow:!!look.lastRow,
      lastColumn:!!look.lastColumn,horizontalBanding:!!look.horizontalBanding,verticalBanding:!!look.verticalBanding};
    const accentNodes:HTMLButtonElement[]=[];
    for(let i=0;i<=6;i++){
      const name=tools.label(i?['强调色 '+i,'Accent '+i]:['黑色','Black']);
      const swatch=button(name,()=>{accent=i;refresh()});
      const bg=accentInk(i)||itemAt(['#000000','#4F81BD','#C0504D','#9BBB59','#8064A2','#4BACC6','#F79646'], i);
      swatch.style.cssText='min-width:22px;width:22px;height:22px;min-height:22px;border:1px solid var(--line);padding:0;border-radius:50%;background:'+bg+';color:white;text-shadow:0 1px 2px #222';
      swatch.dataset.wordTableAccent=String(i);swatch.title=name;
      accentNodes.push(swatch);theme.append(swatch);
    }
    for(const [key,title] of choices) {
      const label=element('label'),check=input(tools.label(title),'','checkbox');
      check.checked=!!draft[key];check.dataset.wordTableLook=key;
      check.addEventListener('change',()=>{draft[key]=check.checked;refresh()});
      label.style.cssText='display:inline-flex;gap:2px;align-items:center;white-space:nowrap';
      label.append(check,tools.label(title));flags.append(label);
    }
    const apply=(item:Fields,diagonal=false)=>{
      reset();tools.app.popups.close();
      const change={kind:'word.setTableProperties' as const,tableId:stringValue(table.id),properties:{styleId:stringValue(item.id),look:{...draft}}};
      const cell=records(records(table.rows)[0]?.cells)[0];
      if(diagonal&&cell){
        const edge={style:'single',size:.5,color:accentInk(accent)||'#000000'};
        tools.app.act(()=>tools.dispatch({kind:'document.batch',commands:[change,{kind:'word.setTableCellProperties',tableId:stringValue(table.id),cellId:stringValue(cell.id),
          properties:{borders:{...object(object(cell.directCellProperties).borders),diagonalDown:edge}}}]}));
      }else tools.app.act(()=>tools.dispatch(change));
    };
    function refresh(){
      reset();
      accentNodes.forEach((n,i)=>{n.textContent=i===accent?'✓':'';n.setAttribute('aria-pressed',String(i===accent))});
      standard.replaceChildren();other.replaceChildren();
      [...standardTablePresets,...otherTablePresets].forEach((family,index)=>{
        const item=presets.find(family,accent);
        if(!item)return;
        const diagonal=index===5;
        const name=diagonal?tools.label(['斜线表头','Diagonal header']):stringValue(item.name??item.id);
        const control=button(name,()=>apply(item,diagonal));
        control.replaceChildren();control.title=name;
        control.dataset.wordTablePreset=String(index);control.dataset.wordStyleId=stringValue(item.id);
        control.dataset.hint=name;
        control.style.cssText='width:100%;height:48px;padding:4px;background:white;display:grid;gap:0;align-items:stretch;justify-items:stretch;overflow:hidden;grid-template-columns:repeat(4,minmax(0,1fr));grid-template-rows:repeat(4,minmax(0,1fr));border:1px solid var(--line)';
        control.setAttribute('aria-pressed',String(item.id===styleId&&!diagonal));
        const paint=tablePaint(item,draft,colors);
        const tint=accentInk(accent)||'#000000';
        for(let i=0;i<16;i++){
          const part=element('span'),style=paint(Math.floor(i/4),i%4,i>=12,i%4===3);
          const grid=/Grid/u.test(family);
          const ink=style.edge||tint;
          part.style.cssText='background-color:'+(style.fill||'white')+';color:'+ink+';position:relative';
          if (grid||index!==0&&(i<4||i>=12||/List/u.test(family)))part.style.borderBottom='1px solid '+ink;
          if(grid){part.style.borderRight='1px solid '+ink;if(i%4===0)part.style.borderLeft='1px solid '+ink}
          if(index&&i<4)part.style.borderTop='1px solid '+ink;
          if(diagonal&&i===0)part.style.backgroundImage='linear-gradient(to top right,transparent 46%,currentColor 47% 53%,transparent 54%)';
          const dash=element('span');dash.style.cssText='position:absolute;left:30%;right:30%;top:45%;height:1px;background:'+tint;
          part.append(dash);control.append(part);
        }
        for(const event of ['pointerenter','focus'])control.addEventListener(event,()=>preview(control,paint));
        for(const event of ['pointerleave','blur'])control.addEventListener(event,()=>{if(owner===control)reset()});
        (index<standardTablePresets.length?standard:other).append(control);
      });
    }
    refresh();
    const library=button(tools.label(['更多表格样式','More table styles']),()=>{reset();tools.app.popups.close();more.click()});
    panel.append(theme,flags,standard,element('strong','',tools.label(['其他样式','Other styles'])),other,library);
    tools.app.popups.open(anchor.getBoundingClientRect(),panel,true,false,'bottom',reset);
  },{disabled:readOnly||!styles.length,compact:true});
  const clear=tools.command(['清除表格样式','Clear table style'],'eraser',table.styleId && !readOnly ? set(null) : undefined);
  return tools.group(['样式','Styles'],styles.length?quick:undefined,gallery,more,clear);
}
