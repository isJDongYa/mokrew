import { button, element, input } from './dom.js';
import { type Fields, type OfficeTools, numeric, object, records, solidColor, stringValue } from './office-ribbon.js';

type Paint = { fill?: string; edge?: string };
const child = (node:unknown, name:string) => records(object(node).children).find(n=>n.name===name);
const attr = (node:unknown, name:string) => records(object(node).attributes).find(n=>n.name===name)?.value;

// Read the resolved style from the document. Cached document colors stay independent of the UI theme.
function surface(properties:Fields):Paint {
  const fill = child(properties.cell,'shd') ?? child(properties.table,'shd');
  const borders = child(properties.cell,'tcBorders') ?? child(properties.table,'tblBorders');
  const line = child(borders,'bottom') ?? child(borders,'insideH') ?? child(borders,'top');
  const color = solidColor(attr(fill,attr(fill,'val')==='solid'?'color':'fill'));
  const edge = solidColor(attr(line,'color'));
  return {...(color ? {fill:color} : {}), ...(edge ? {edge} : {})};
}

function tablePaint(style:Fields, look:Fields) {
  const resolved = object(style.computed);
  const base = surface(resolved);
  const conditions = new Map(records(resolved.conditions).map(c=>[c.type,surface(object(c.computed))]));
  const band = (name:string) => numeric(Number(attr(child(resolved.table,name),'val'))) || 1;
  const rowBand = band('tblStyleRowBandSize'), columnBand = band('tblStyleColBandSize');
  return (row:number, col:number, lastRow:boolean, lastCol:boolean) => {
    const cell = {...base};
    const apply = (key:string) => Object.assign(cell,conditions.get(key));
    const r = row - Number(!!look.firstRow), c = col - Number(!!look.firstColumn);
    if (look.horizontalBanding && r>=0) apply(Math.floor(r/rowBand)%2 ? 'band2Horz' : 'band1Horz');
    if (look.verticalBanding && c>=0) apply(Math.floor(c/columnBand)%2 ? 'band2Vert' : 'band1Vert');
    if (look.firstColumn && col===0) apply('firstCol');
    if (look.lastColumn && lastCol) apply('lastCol');
    if (look.firstRow && row===0) apply('firstRow');
    if (look.lastRow && lastRow) apply('lastRow');
    if (look.firstRow && look.firstColumn && row===0 && col===0) apply('nwCell');
    if (look.firstRow && look.lastColumn && row===0 && lastCol) apply('neCell');
    if (look.lastRow && look.firstColumn && lastRow && col===0) apply('swCell');
    if (look.lastRow && look.lastColumn && lastRow && lastCol) apply('seCell');
    return cell;
  };
}

export function wordTableStyleGallery(tools:OfficeTools, word:Fields, table:Fields, readOnly:boolean) {
  const styles = records(object(word.styleSheet).styles).filter(s=>s.type==='table' && s.id);
  const quick = element('div','word-quick-styles word-table-gallery');
  const look = object(table.look);
  const set = (styleId:unknown) => ({kind:'word.setTableProperties',tableId:table.id,properties:{styleId}});
  const restores:(()=>void)[] = [];
  let owner:HTMLElement|undefined;
  const reset = () => {
    restores.splice(0).forEach(restore=>restore());
    owner=undefined;
  };
  const preview = (tile:HTMLElement, paint:ReturnType<typeof tablePaint>) => {
    if (owner===tile || readOnly) return;
    reset();
    const pane=quick.closest('.document-pane');
    if (!pane) return;
    owner=tile;
    const rows = records(table.rows);
    const cells = new Map<string,{cell:Fields; paint:Paint}>();
    rows.forEach((row,y)=>{
      const items=records(row.cells);
      items.forEach((cell,x)=>cells.set(stringValue(cell.id),{cell,paint:paint(y,numeric(cell.gridColumnIndex),y===rows.length-1,x===items.length-1)}));
    });
    const selector='table[data-word-table="'+CSS.escape(stringValue(table.id))+'"] [data-word-cell]';
    for (const node of pane.querySelectorAll<HTMLElement>(selector)) {
      const part=cells.get(node.dataset.wordCell!);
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
    const paint=tablePaint(item,look);
    const control=button(name,()=>{
      reset();
      if (popup) tools.app.popups.close();
      if (item.id!==table.styleId) tools.app.act(()=>tools.dispatch(set(item.id)));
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
    for(const event of ['pointerleave','blur']) control.addEventListener(event,()=>{if(owner===control)reset()});
    return control;
  };
  const shortlist=styles.slice(0,6), active=styles.find(s=>s.id===table.styleId);
  if(active&&!shortlist.includes(active))shortlist[5]=active;
  for (const style of shortlist) quick.append(tile(style));
  const more=tools.action(['全部表格样式','All table styles'],'table-properties',anchor=>{
    const panel=element('div','menu word-style-gallery');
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
      else tiles[Math.min(next,tiles.length-1)]!.focus();
    });
    tools.app.popups.toolbar(()=>anchor.isConnected?anchor.getBoundingClientRect():undefined,panel,reset,anchor);
    search.focus({preventScroll:true});
  },{disabled:readOnly||!styles.length});
  const clear=tools.command(['清除表格样式','Clear table style'],'eraser',table.styleId && !readOnly ? set(null) : undefined);
  return tools.group(['样式','Styles'],styles.length?quick:undefined,more,clear);
}
