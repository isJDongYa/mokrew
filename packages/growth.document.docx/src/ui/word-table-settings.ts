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
import type { WordDocumentEditCommand, WordCommand } from '../engine/docxRuntime/wordTypes.js';
import type { WordTools } from './word-tools.js';
import { newWordParagraphId } from './word-paragraphs.js';
import { openWordSurfaceBorders } from './word-borders.js';
import { wordTableSubmenu } from './word-table-menu.js';
import { wordTableStylePaint } from './word-table-style-paint.js';
import type { WordTablePen } from './word-table-border-panel.js';
import { wordTableStyleGallery } from './word-table-style-gallery.js';
import { wordTableDirectionOption } from './word-table-appearance.js';
import { isWordTextEditable } from './word-format-controls.js';
import { wordTableCellAddress, wordTableFormula, wordTableFormulaDetails } from '@mokrew/docx-shared/table-formula';
import { element } from '@mokrew/workbench/ui/elements';
import { wordTableMergeTarget } from './word-table-tools.js';
import type { Caption } from '@mokrew/workbench/ui/values';
import { optionalField, itemAt, isList, type Fields, object, records, numeric, stringValue } from '@mokrew/contracts/field-values';
import type { OfficeTab } from '@mokrew/document/ui/office-ribbon';
import type { WordSelection } from './word-workbench.js';
import { cm, pts, wordCentimeters, openWordSettings, changes, unit, flag, opt, type Field } from './word-settings.js';

const title:Caption = ['表格属性','Table properties'];
const sides = [['top',['上边距（厘米）','Top (cm)']],['bottom',['下边距（厘米）','Bottom (cm)']],
  ['left',['左边距（厘米）','Left (cm)']],['right',['右边距（厘米）','Right (cm)']]] as const;
function cellMetrics(table:Fields,row:Fields,cell:Fields,metrics:WordSelection['tableMetrics']) {
  const tableId = stringValue(table.id), rowId = stringValue(row.id), cellId = stringValue(cell.id);
  const height = numeric(row.height) || metrics?.autoHeights?.[stringValue(rowId)] || metrics?.rows.find(r=>r.rowId===rowId)?.height || 0;
  const columns = metrics?.columns ?? (isList(table.columnWidths) ? table.columnWidths.map(numeric) : []);
  const column = numeric(cell.gridColumnIndex);
  const width = columns[column] ?? 0;
  const setRow = (properties:Fields) => ({kind:'word.setTableRowProperties' as const,tableId,rowId,properties});
  const setCell = (properties:Fields) => ({kind:'word.setTableCellProperties' as const,tableId,cellId,properties});
  const setTable = (properties:Fields) => ({kind:'word.setTableProperties' as const,tableId,properties});
  const resize = (value:number) => ({kind:'word.resizeTableColumn' as const,tableId,column,measuredColumns:columns,delta:value-width,growTable:true});
  return {table,row,cell,height,width,column,columns,setRow,setCell,setTable,resize};
}
// Each column edit sees the grid produced by the preceding edit. No neighboring
// column is used to absorb the difference when setting an explicit width.
function columnChanges(table:Fields, columns:number[], values:Map<number,number>) {
  const grid = columns.slice();
  const result:WordCommand<'word.resizeTableColumn'>[] = [];
  for (const [column, value] of values) {
    const delta = value - itemAt(grid, column);
    if (Math.abs(delta)<.025) continue;
    result.push({kind:'word.resizeTableColumn' as const,tableId:stringValue(table.id),column,measuredColumns:grid.slice(),delta,growTable:true});
    grid[column] = value;
  }
  return result;
}
export function tableSizeControls(tools:WordTools, target:WordSelection, enabled:boolean, cells:Fields[]) {
  if (!target.table || !target.row || !target.cell) return;
  const {table,columns} = cellMetrics(target.table,target.row,target.cell,target.tableMetrics);
  const ids = new Set(cells.map(c=>c.id));
  const rows = records(table.rows).filter(r=>records(r.cells).some(c=>ids.has(c.id)));
  const indices = [...new Set(cells.map(c=>numeric(c.gridColumnIndex)))];
  const uniform = (items:number[])=>items.length && items.every(num=>cm(num)===cm(itemAt(items, 0))) ? items[0] : undefined;
  const heights = new Map(target.tableMetrics?.rows.map(r=>[r.rowId,target.tableMetrics?.autoHeights?.[r.rowId]??r.height]));
  const sizes=wordCentimeters(tools,[
    {name:['行高（厘米）','Row height (cm)'],...optionalField('value', uniform(rows.map(row=>numeric(row.height)||heights.get(stringValue(row.id))||0))),
      update:next=>changes(rows.map(row=>({kind:'word.setTableRowProperties' as const,tableId:stringValue(table.id),rowId:stringValue(row.id),
        properties:{height:next,heightRule:row.heightRule === 'exact'?'exact':'at-least'}})))},
    {name:['列宽（厘米）','Column width (cm)'],...optionalField('value', uniform(indices.map(i=>columns[i]||0))),
      disabled:indices.some(i=>!columns[i]) || cells.some(c=>numeric(c.colSpan)>1),
      update:next=>changes(columnChanges(table,columns,new Map(indices.map(i=>[i,next]))))},
  ],enabled && rows.length>0 && !cells.some(c=>c.verticalMerge));
  for (const input of sizes.querySelectorAll('input')) input.min='.01';
  return sizes;
}
export function tableProperties(tools:WordTools,target:WordSelection,anchor:HTMLElement,restore?:()=>void) {
  if (!target.table || !target.cell || !target.row) return;
  const {table,row,cell,columns,column,setTable,setCell} = cellMetrics(target.table,target.row,target.cell,target.tableMetrics);
  const columnKey = (index:number)=>index===column?'column':'column'+index;
  const rows = records(table.rows), index = rows.findIndex(r=>r.id === row.id);
  const inherited:Fields = {top:0,bottom:0,left:5.4,right:5.4,...object(table.cellMargins)};
  const direct = object(object(cell.directCellProperties).margins);
  const margins = {...inherited,...object(cell.margins)};
  const tableWidth = object(table.width);
  const position = object(table.floatingPosition);
  const horizontal = object(position.horizontal), vertical = object(position.vertical), distances = object(position.distances);
  const anchors = opt(['margin','页边距','Margin'],['page','页面','Page'],['text','文字','Text']);
  const floating:Field[] = [
    {key:'xBase',title:['水平基准','Horizontal anchor'],value:horizontal.anchor??'margin',options:anchors},
    {key:'yBase',title:['垂直基准','Vertical anchor'],value:vertical.anchor??'margin',options:anchors},
    unit('x',['水平位置（厘米）','Horizontal position (cm)'],cm(numeric(horizontal.offset)),-55,55),
    unit('y',['垂直位置（厘米）','Vertical position (cm)'],cm(numeric(vertical.offset)),-55,55),
    ...sides.map(([key,name])=>unit('gap'+key,['距正文'+name[0],'Text distance '+name[1]],cm(numeric(distances[key])),0,55)),
  ];
  const rowKey = (at:number,key:string) => at===index ? key : key+'-'+at;
  const header = (d:Record<string,string>,at:number) => (d[rowKey(at,'header')] ?? String(!!rows[at]?.repeatHeader)) === 'true';
  const measured = new Map(target.tableMetrics?.rows.map(r=>[r.rowId,target.tableMetrics?.autoHeights?.[r.rowId]??r.height]));
  const visited = new Set<number>();
  function rowFields(at:number):Field[] {
    visited.add(at);
    const current = itemAt(rows, at), key = (name:string)=>rowKey(at,name);
    const height = numeric(current.height) || measured.get(stringValue(current.id)) || 0;
    const inactive = (d:Record<string,string>)=>d[key('specified')]!=='true';
    return [
      flag(key('specified'),['指定高度','Specify height'],current.height!==undefined),
      {...unit(key('height'),[`第 ${at+1} 行高（厘米）`,`Row ${at+1} height (cm)`],cm(height),.01),disabled:inactive},
      {key:key('rule'),title:['行高规则','Height rule'],value:current.heightRule==='exact'?'exact':'at-least',disabled:inactive,
        options:opt(['at-least','最小值','At least'],['exact','固定值','Exact'])},
      flag(key('split'),['允许跨页断行','Allow row to split'],!current.cantSplit),
      flag(key('header'),['重复标题行','Repeat header'],!!current.repeatHeader,d=>
        !header(d,at) && at>0 && !header(d,at-1) || !!current.repeatHeader && header(d,at) && at+1<rows.length && header(d,at+1)),
    ];
  }
  const gridWidth=columns.reduce((total,width)=>total+width,0);
  const percent=(width:number)=>Number((width*100/gridWidth).toFixed(2));
  const selectedColumns = wordTableMergeTarget(target)?.cells.map(c=>numeric(c.gridColumnIndex)+1) ?? [];
  const firstColumn = selectedColumns.reduce((n,c)=>Math.min(n,c),Infinity);
  const lastColumn = selectedColumns.reduce((n,c)=>Math.max(n,c),0);
  const scope = firstColumn < lastColumn ? tools.label(['选区第 '+firstColumn+'–'+lastColumn+' 列 · ',
    'Selection columns '+firstColumn+'–'+lastColumn+' · ']) : '';
  function columnFields(i:number):Field[] {
    const width=itemAt(columns, i), key=columnKey(i), unitKey=key+'Unit';
    const disabled=()=>!width || !gridWidth;
    let previous='cm';
    const changed=(d:Record<string,string>):Record<string,string>=>{
      const next=d[unitKey] ?? previous;
      if (next===previous) return {};
      previous=next;
      if (!d[key] || disabled()) return {};
      const value=Number(d[key]);
      return {[key]:String(next==='percent' ? percent(value===cm(width)?width:pts(value)) :
        cm(value===percent(width)?width:gridWidth*value/100))};
    };
    return [
      {key:unitKey,title:['列宽单位','Column width unit'],value:'cm',disabled,
        options:opt(['cm','厘米','cm'],['percent','百分比','Percent']),link:changed},
      {...unit(key,[scope+'第 '+(i+1)+' 列宽',scope+'Column '+(i+1)+' width'],cm(width),.01),disabled},
    ];
  }
  const fixedWidth = tableWidth.type !== 'auto' && tableWidth.value!==undefined;
  let preferredUnit=fixedWidth ? tableWidth.type==='percent'?'percent':'point':'auto';
  const switchWidth=(unit:string,current:number)=>{
    const from=preferredUnit;
    preferredUnit=unit;
    const points=from==='auto'||!current ? gridWidth : from==='percent'?gridWidth*current/100:pts(current);
    const value=from===unit?current:unit==='auto'?0:unit==='percent'?gridWidth?percent(points):100:cm(points);
    return {specifiedWidth:String(unit!=='auto'),widthType:unit,tableWidth:String(value)};
  };
  // Keep confirmed child edits inside the table draft until the parent commits.
  const surface:Fields={};
  const editBorders=(owner:HTMLButtonElement)=>{
    const source={...table,...surface,borders:{...object(table.borders),...object(surface.borders)}};
    openWordSurfaceBorders(tools,owner,[{id:'table',name:['表格','Table'],source,apply:patch=>{
      if(patch.shading)surface.shading=patch.shading;
      if(patch.borders)surface.borders={...object(object(table.directTableProperties).borders),
        ...object(surface.borders),...object(patch.borders)};
      return undefined;
    }}],'table');
  };
  openWordSettings(tools,anchor,title,[
    { name:['表格','Table'],footerAction:{name:['边框和底纹…','Borders and shading…'],open:editBorders},fields:[
      {key:'alignment',title:['表格对齐','Alignment'],value:table.alignment ?? 'left',
        options:opt(['left','左对齐','Left'],['center','居中','Center'],['right','右对齐','Right'])},
      {...unit('indent',['左缩进（厘米）','Indent (cm)'],cm(numeric(table.indent))),disabled:d=>d.alignment!=='left'},
      {key:'layout',title:['布局','Layout'],value:table.layout??'autofit',options:opt(['autofit','自动调整','Autofit'],['fixed','固定列宽','Fixed'])},
      {...flag('specifiedWidth',['指定宽度','Specify width'],fixedWidth),
        link:d=>switchWidth(d.specifiedWidth==='true'?'point':'auto',Number(d.tableWidth))},
      {key:'widthType',title:['首选宽度单位','Width unit'],value:preferredUnit,
        options:opt(['auto','自动','Auto'],['point','厘米','cm'],['percent','百分比','Percent']),
        link:d=>switchWidth(d.widthType ?? 'auto',Number(d.tableWidth))},
      {...unit('tableWidth',['首选宽度','Preferred width'],tableWidth.type==='percent'?tableWidth.value:cm(numeric(tableWidth.value)),.01),
        disabled:d=>d.widthType==='auto'},
      flag('floating',['文字环绕','Wrap text'],!!table.floatingPosition),
    ], options:{name:['表格定位','Table positioning'],fields:floating,disabled:d=>d.floating!=='true'}},
    { name:['表格选项','Table options'],footer:true,fields:[
      ...sides.map(([key,name])=>unit('default-'+key,name,cm(numeric(inherited[key])))),
      flag('allowSpacing',['允许调整单元格间距','Allow spacing between cells'],numeric(table.cellSpacing)>0),
      {...unit('cellSpacing',['单元格间距（厘米）','Cell spacing (cm)'],cm(numeric(table.cellSpacing))),
        disabled:d=>d.allowSpacing!=='true'},
    ]},
    { name:['行','Row'],fields:[],sequence:{
      current:index,count:rows.length,previous:['上一行','Previous row'],next:['下一行','Next row'],fields:rowFields,
    }},
    { name:['列','Column'],fields:[],sequence:{
      current:column,count:columns.length,previous:['上一列','Previous column'],next:['下一列','Next column'],
      fields:columnFields,
    }},
    { name:['单元格','Cell'],fields:[
      unit('cellWidth',['单元格宽度（厘米）','Cell width (cm)'],
        cm(columns.slice(column,column+Math.max(1,numeric(cell.colSpan))).reduce((n,w)=>n+w,0)),.01),
      {key:'verticalAlign',title:['垂直对齐','Vertical alignment'],value:cell.verticalAlign??'top',
        options:opt(['top','顶端','Top'],['center','居中','Center'],['bottom','底端','Bottom'])},
      {key:'direction',title:['文字方向','Direction'],value:wordTableDirectionOption(cell.textDirection),
        options:opt(['lrTb','横向','Horizontal'],['tbRl','纵向','Vertical'],['btLr','纵向反转','Reverse vertical'],
          ['tbRlV','纵向直立','Vertical upright'],['tbLrV','纵向直立（从左向右）','Vertical upright (left to right)'])},
    ], options:{name:['单元格选项','Cell options'],fields:[
      flag('inherit',['与整张表格相同','Use table margins'],!Object.keys(direct).length),flag('fitText',['适应文字','Fit text'],!!cell.fitText),
      ...sides.map(([key,name]):Field=>({...unit(key,name,cm(numeric(margins[key]))),inheritFrom:'default-'+key,disabled:d=>d.inherit==='true'})),
    ]}},
    { name:['替代文字','Alt text'],fields:[
      {key:'caption',title:['标题','Title'],value:table.caption},{key:'description',title:['说明','Description'],value:table.description},
    ]},
  ],(d,dirty)=>{
    const t:Fields={...surface},c:Fields={},commands:WordDocumentEditCommand[]=[];
    for (const key of ['alignment','layout','caption','description']) if (dirty.has(key)) t[key] = d[key]?.trim() || null;
    if(dirty.has('indent'))t.indent=pts(Number(d.indent));
    if(dirty.has('allowSpacing')||dirty.has('cellSpacing'))t.cellSpacing=d.allowSpacing==='true'?pts(Number(d.cellSpacing)):0;
    const editedSides = sides.filter(([side])=>dirty.has('default-'+side));
    if (editedSides.length) t.cellMargins = {
      ...object(object(table.directTableProperties).cellMargins),
      ...Object.fromEntries(editedSides.map(([side])=>[side,pts(Number(d['default-'+side]))])),
    };
    if (dirty.has('widthType')||dirty.has('tableWidth')) {
      if (d.widthType !== 'auto' && Number(d.tableWidth)<=0) throw new Error(tools.label(['请输入首选宽度','Enter a preferred width']));
      t.width = d.widthType==='auto'?{type:'auto'}:d.widthType==='percent'?{type:'percent',value:Number(d.tableWidth)}:
        {type:'points',value:pts(Number(d.tableWidth))};
    }
    const rowCommands:WordCommand<'word.setTableRowProperties'>[]=[];
    for (const at of visited) {
      const key = (name:string)=>rowKey(at,name);
      const r:Fields = {};
      if (['specified','height','rule'].some(name=>dirty.has(key(name)))) {
        r.height = d[key('specified')] === 'true' ? pts(Number(d[key('height')])) : null;
        if (r.height!==null) r.heightRule = d[key('rule')];
      }
      if (dirty.has(key('split'))) r.cantSplit = d[key('split')]!=='true';
      if (dirty.has(key('header'))) {
        if (header(d,at) && rows.slice(0,at).some((_,n)=>!header(d,n))) {
          throw new Error(tools.label(['请从首行开始连续设置标题行。','Repeat contiguous header rows starting at the top.']));
        }
        r.repeatHeader = header(d,at);
      }
      if (Object.keys(r).length) rowCommands.push({kind:'word.setTableRowProperties' as const,tableId:stringValue(table.id),rowId:stringValue(itemAt(rows, at).id),properties:r});
    }
    if (dirty.has('cellWidth')) c.width={type:'points',value:pts(Number(d.cellWidth))};
    if (dirty.has('verticalAlign')) c.verticalAlign=d.verticalAlign;
    if (dirty.has('direction')) c.textDirection=d.direction;
    if (dirty.has('fitText')) c.fitText=d.fitText==='true';
    if (dirty.has('inherit')||sides.some(([s])=>dirty.has(s))) c.margins = d.inherit==='true'?null:
      Object.fromEntries(sides.map(([key])=>[key,dirty.has(key)?pts(Number(d[key])):numeric(margins[key])]));
    if (dirty.has('floating') || floating.some(field=>dirty.has(field.key))) {
      commands.push({kind:'word.positionTable' as const,tableId:stringValue(table.id),position:d.floating!=='true'?null:{
        horizontal:stringValue(d.xBase),vertical:stringValue(d.yBase),x:pts(Number(d.x)),y:pts(Number(d.y)),
        left:pts(Number(d.gapleft)),right:pts(Number(d.gapright)),top:pts(Number(d.gaptop)),bottom:pts(Number(d.gapbottom)),
      }});
    }
    if (Object.keys(t).length) commands.push(setTable(t));
    commands.push(...rowCommands);
    if (Object.keys(c).length) commands.push(setCell(c));
    const widths = new Map<number,number>();
    let relative=false;
    columns.forEach((width,i)=>{
      const key=columnKey(i);
      if (!dirty.has(key) && !dirty.has(key+'Unit')) return;
      const value=Number(d[key]);
      if (d[key+'Unit']==='percent') {
        if (value===percent(width)) return;
        if (!(value>0 && value<=100)) throw new Error(tools.label(['请输入 0 到 100 之间的列宽百分比','Enter a column percentage from 0 to 100']));
        widths.set(i,Math.round(gridWidth*value/5)/20);
        relative=true;
      } else if (value!==cm(width)) widths.set(i,pts(value));
    });
    if (relative) {
      // Percentage widths refer to the whole grid. Retain its total and divide the remainder proportionally.
      const free=columns.flatMap((width,i)=>widths.has(i)?[]:[i]);
      let remaining=Math.round(gridWidth*20)-[...widths.values()].reduce((sum,w)=>sum+Math.round(w*20),0);
      let source=free.reduce((sum,i)=>sum+itemAt(columns, i),0);
      if (remaining<free.length || !free.length && Math.abs(remaining)>1 || [...widths.values()].some(w=>w<=0)) {
        throw new Error(tools.label(['请为各列保留可用宽度，整表列宽合计应为 100%','Leave space for every column. Total width must be 100%.']));
      }
      for (const i of free) {
        const twips=Math.round(remaining*itemAt(columns, i)/source);
        if (twips<1) throw new Error(tools.label(['列宽过小','Column width is too small']));
        widths.set(i,twips/20);
        remaining-=twips;
        source-=itemAt(columns, i);
      }
    }
    commands.push(...columnChanges(table,columns,widths));
    if (commands.length) return changes(commands);
    return undefined;
  },undefined,restore);
}

export function tableFormPreview(describe:(fields:Record<string,string>)=>{message:string;valid:boolean}) {
  return (form:HTMLFormElement,read:()=>Record<string,string>)=>{
    const accept = form.querySelector<HTMLButtonElement>('button[type=submit]');
    if (!accept) return;
    const summary = element('output','word-table-form-preview');
    summary.setAttribute('aria-live','polite');
    accept.before(summary);
    const update = ()=>{
      const {message,valid}=describe(read());
      summary.textContent=message;
      summary.toggleAttribute('data-invalid',!valid);
      accept.disabled=!valid;
    };
    form.addEventListener('input',update);
    form.addEventListener('change',update);
    update();
    return ()=>{form.removeEventListener('input',update);form.removeEventListener('change',update)};
  };
}

// A row calculates into the next column. A column calculates into the next
// row. Neither a merged cell nor an occupied destination can be overwritten.
function quickRange(target:WordSelection,word:Fields) {
  const region=wordTableMergeTarget(target);
  if(!region||region.cells.length<2)return;
  const across=region.top===region.bottom;
  const first=numeric(region.cells[0]?.gridColumnIndex);
  const last=numeric(region.cells.at(-1)?.gridColumnIndex);
  if(!across&&first!==last)return;
  if(region.cells.some((c,i)=>c.gridColumnIndex!==first+(across?i:0)||numeric(c.colSpan)>1||c.verticalMerge))return;
  const range=wordTableCellAddress(region.top,first)+':'+wordTableCellAddress(region.bottom,last);
  const rows=records(target.table?.rows);
  const row=rows[region.bottom+(across?0:1)];
  const next=records(row?.cells).find(c=>c.gridColumnIndex===last+(across?1:0));
  const blocks=records(next?.blocks);
  const candidate=blocks[0];
  const writable=blocks.length===1 && !next?.verticalMerge && numeric(next?.colSpan)<=1
    && candidate?.type==='paragraph' && !candidate.text && isWordTextEditable(records(candidate.runs))
    && !records(word.fields).some(f=>f.paragraphId===candidate.id);
  // An occupied result cell can locate the range for preview, but is never modified.
  let anchor=candidate;
  if (anchor?.type!=='paragraph' || next?.verticalMerge) {
    const selected=new Set(region.cells.map(c=>c.id));
    const outside=rows.flatMap(r=>records(r.cells)).find(c=>!selected.has(c.id) && !c.verticalMerge && records(c.blocks)[0]?.type==='paragraph');
    anchor=records(outside?.blocks)[0];
  }
  if (anchor?.id) return {range,paragraphId:stringValue(anchor.id),writable,across};
  return undefined;
}

export function tableFormulaGroup(tools:WordTools,target:WordSelection,word:Fields,readOnly:boolean) {
  const multiple=target.cellRange && target.cellRange.startCellId!==target.cellRange.endCellId;
  const selection=multiple ? quickRange(target,word) : undefined;
  const paragraphId = multiple ? selection?.paragraphId??'' : stringValue(target.paragraph?.id);
  const table = target.table;
  const tables = table ? [table] : [];
  const fields = records(word.fields).filter(field=>field.paragraphId===paragraphId && /^\s*=/u.test(stringValue(field.instruction)));
  const existing = fields[0];
  const available = table && paragraphId && !readOnly && (!multiple || selection?.writable) && fields.length<2 && !existing?.locked;
  const compute = (instruction:string) => {
    const result = wordTableFormula(tables,paragraphId,instruction);
    if (result===undefined) throw new Error(tools.label(['请检查函数、单元格引用、计算方向及数值。','Check the function, cell references, direction and numeric values.']));
    return existing ? {kind:'word.updateField' as const,fieldId:stringValue(existing.id),instruction,result}
      : {kind:'word.insertField' as const,paragraphId,offset:multiple?0:target.end??0,representation:'simple' as const,instruction,result};
  };
  const ops = ['SUM','AVERAGE','MAX','MIN','COUNT','SUM'];
  const names = ['求和','平均值','最大值','最小值','计数','人民币大写'];
  const preferred = selection?.range ?? (wordTableFormula(tables,paragraphId,'=SUM(ABOVE)')!==undefined ? 'ABOVE'
    : wordTableFormula(tables,paragraphId,'=SUM(LEFT)')!==undefined?'LEFT':'ABOVE');
  const base = (!multiple && stringValue(existing?.instruction)) || '=SUM('+preferred+')';
  const format = base.match(/\\#\s*"([^"]+)"|\\\*\s*DBNUM2/iu);
  const expression=(d:Record<string,string>)=>(d.formula??'').trim() +
    (!d.number?'':d.number==='DBNUM2'?' \\* DBNUM2':' \\# "'+d.number+'"');
  const preview=tableFormPreview(d=>{
    const info=wordTableFormulaDetails(tables,paragraphId,expression(d));
    if (!info) return {valid:false,message:tools.label(['请检查公式、引用范围及计算方向。','Check the formula, range and direction.'])};
    const {range,target,numeric,blank,text,result}=info;
    const empty=tools.label(['无可用数值','No numeric result']);
    const counts=tools.label(['数值 '+numeric+'，跳过空白 '+blank+'、文本 '+text,
      numeric+' numeric, skipped '+blank+' blanks and '+text+' text cells']);
    return {valid:result!==undefined,message:(range||'∅')+' → '+target+'   '+(result??empty)+'\n'+counts};
  });
  const quick=wordTableFormulaDetails(tables,paragraphId,'=SUM('+preferred+')');
  return tools.group(['计算','Calculate'],tools.form(['表格公式','Table formula'],'function-square',[
    {id:'formula',label:['公式','Formula'],...optionalField('value', base.split('\\')[0]?.trim())},
    {id:'number',label:['数字格式','Number format'],value:format?.[1]??(format?'DBNUM2':''),
      options:opt(['','常规','General'],['0','整数','Integer'],['0.00','0.00','0.00'],['#,##0.00','#,##0.00','#,##0.00'],['DBNUM2','人民币大写','RMB in words'])},
    {id:'library',label:['函数库','Functions'],value:'',options:[
      ['', ['插入函数','Insert function']],...['SUM','AVERAGE','MIN','MAX','COUNT','PRODUCT','ABS','AND','OR','NOT','DEFINED','IF','INT','MOD','ROUND','SIGN'].map(name=>[name,[name,name]] as const),
    ]},
  ],available ? d=>compute(expression(d)):undefined,'position',(form,read)=>{
    const entry=form.querySelector('input');
    if (!entry) return;
    const library=itemAt(form.querySelectorAll('select'), 1);
    library.addEventListener('change',()=>{
      const name=library.value;
      if (!name) return;
      const value=entry.value.trim();
      const argument=/^=\s*[A-Z]+\(([^()]*)\)$/iu.exec(value)?.[1]??(value.replace(/^=\s*/u,'')||preferred);
      entry.value='='+name+'('+argument+')';
      library.value='';
      entry.focus();
      entry.setSelectionRange(name.length+2,entry.value.length-1);
      entry.dispatchEvent(new Event('input',{bubbles:true}));
    });
    return preview(form,read);
  }),
  wordTableSubmenu(tools,['快速计算','Quick calculation'],'sigma',available||selection?ops.map((op,i)=>{
    const instruction='='+op+'('+preferred+')'+(i===5?' \\* DBNUM2':'');
    const info=selection ? wordTableFormulaDetails(tables,paragraphId,instruction) : quick;
    const temporary=tools.label(['仅预览','Preview only']);
    return [i===5?'currency':op,{
      label:tools.label([itemAt(names, i),op])+' ('+preferred+')',
      ...optionalField('shortcut', selection ? (info?.result??'—')+' · '+(available?'→ '+(info?.target??''):temporary)
        : quick?.range ? quick.range+' → '+quick.target : undefined),
      disabled: !available || !info || (!info.numeric && op!=='COUNT') || !!selection && info.result===undefined,
      disabledReason:!available ? tools.label(selection?.across
        ? ['请在选区右侧预留空单元格','Leave an empty cell to the right of the selection']
        : ['请在选区下方预留空单元格','Leave an empty cell below the selection'])
        : tools.label(['此方向没有可用于该计算的数值','No usable numbers in this direction']),
      run:()=>{if(available)tools.app.act(()=>tools.dispatch(compute(instruction)))},
    }] as const;
  }):[]));
}

export function wordTableStyleTab(tools:WordTools, target:WordSelection, word:Fields, readOnly:boolean, tab:OfficeTab, pen?:WordTablePen):OfficeTab {
  const table = target.table;
  if (!table) return tab;
  const selected = target.cell;
  const diagonal = (name:string) => {
    const borders = {...object(selected?.borders)};
    delete borders.diagonalDown; delete borders.diagonalUp;
    if (name !== 'none') borders[name]={style:'single',size:.5,color:'#555555'};
    return selected && !readOnly ? {kind:'word.setTableCellProperties' as const,tableId:stringValue(table.id),cellId:stringValue(selected.id),properties:{borders}}:undefined;
  };
  const blocks = records(selected?.blocks);
  const labels = tools.action(['编辑斜线表头','Edit diagonal header'],'pencil',anchor=>{
    if (!target.table || !target.row || !target.cell) return;
    const {height,width,setRow,resize} = cellMetrics(target.table,target.row,target.cell,target.tableMetrics);
    const top = stringValue(blocks[0]?.text), bottom = stringValue(blocks[1]?.text);
    const direction = object(selected?.borders).diagonalUp ? 'diagonalUp' : 'diagonalDown';
    openWordSettings(tools,anchor,['编辑斜线表头','Edit diagonal header'],[{
      name:['方向和文字','Direction and labels'], fields:[
        {key:'direction',title:['斜线方向','Direction'],value:direction,options:opt(
          ['diagonalDown','左上至右下','Top left to bottom right'],['diagonalUp','左下至右上','Bottom left to top right'])},
        {key:'top',title:['上侧文字','Upper label'],value:top},
        {key:'bottom',title:['下侧文字','Lower label'],value:bottom},
        unit('height',['行高（厘米）','Height (cm)'],cm(height),.1,55),
        {...unit('width',['列宽（厘米）','Width (cm)'],cm(width),.1,55),disabled:()=>numeric(selected?.colSpan)>1 || !width},
      ],
    }],(d,dirty)=>{
      const down = d.direction === 'diagonalDown';
      const border = diagonal(d.direction ?? "diagonalDown");
      if (!border || d.top === undefined || d.bottom === undefined) return;
      const commands:WordDocumentEditCommand[] = [border];
      if (dirty.has('height')) commands.push(setRow({height:pts(Number(d.height)),heightRule:'at-least'}));
      if (dirty.has('width')) commands.push(resize(pts(Number(d.width))));
      const first = stringValue(itemAt(blocks, 0).id);
      function label(paragraphId:string, before:string, after:string, right:boolean) {
        if (before !== after) commands.push({kind:'word.editTextSelection' as const,paragraphId,startOffset:0,endOffset:before.length,text:after});
        commands.push({kind:'word.setParagraphFormat' as const,paragraphId,paragraphFormat:{alignment:right?'right':'left'}});
      }
      label(first,top,d.top,down);
      if (blocks[1] || d.bottom) {
        const second = stringValue(blocks[1]?.id) || newWordParagraphId();
        if (!blocks[1]) commands.push({kind:'word.splitAtSelection' as const,paragraphId:first,startOffset:d.top.length,endOffset:d.top.length,newParagraphId:second});
        label(second,bottom,d.bottom,!down);
      }
      return changes(commands);
    }, (node,d)=>{
      const cell = element('div','word-diagonal-header-preview');
      const scale = Math.min(38,290 / (Number(d.width)||1),120 / (Number(d.height)||1));
      cell.style.width = Math.max(48,Number(d.width)*scale)+'px';
      cell.style.height = Math.max(44,Number(d.height)*scale)+'px';
      cell.dataset.direction = d.direction;
      cell.append(element('span','',d.top),element('span','',d.bottom));
      node.replaceChildren(cell);
    });
  },{disabled:readOnly || !target.row || !selected || !!target.cellRange || !blocks.length || blocks.length>2 ||
    blocks.some(p=>p.type!=='paragraph' || !isWordTextEditable(records(p.runs)))});
  return {...tools.tab('table-style',['表格样式','Table styles'],
    wordTableStyleGallery(tools,word,table,readOnly),
    wordTableStylePaint(tools,target,word,readOnly?undefined:pen),
    ...tab.groups.filter(g=>g.caption===tools.label(['边框工具','Border tools'])||g.caption===tools.label(['单元格','Cell']))
      .map(g=>g.caption===tools.label(['边框工具','Border tools'])?{...g,controls:g.controls.slice(1)}:g),
    tools.group(['表头','Header'],tools.menu(['斜线表头','Diagonal header'],'slash',[
      tools.item(['左上至右下','Top left to bottom right'],diagonal('diagonalDown')),
      tools.item(['左下至右上','Bottom left to top right'],diagonal('diagonalUp')),
      tools.item(['移除斜线','Remove diagonal'],diagonal('none')),
    ]),labels),
  ),contextual:true};
}
