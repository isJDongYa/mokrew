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
import type { WordCommand, WordDocumentEditCommand, WordTableOptions, WordTableCellPropertiesEdit } from '../engine/docxRuntime/wordTypes.js';
import type { WordTools } from './word-tools.js';
import { wordTablePaintButtons } from './word-table-style-paint.js';
import { insertTableGallery } from './word-table-insert-gallery.js';
import type { WordMenuEntry } from './word-native-menu.js';
import { wordTableSubmenu } from './word-table-menu.js';
import { directionTitle, wordDirectionDialog } from './word-direction.js';
import { changes, flag, openWordSettings, opt } from './word-settings.js';
import { wordColorPicker, wordShadingColor } from './word-color-picker.js';
import { tableFormPreview, tableProperties, tableSizeControls } from './word-table-settings.js';
import { wordTableDirectionOption } from './word-table-appearance.js';
import { optionalField, itemAt, numeric, object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import { button, element, field, input } from '@mokrew/workbench/ui/elements';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { OfficeField, OfficeOption } from '@mokrew/document/ui/office-ribbon';
import type { WordWorkbench, WordSelection } from './word-workbench.js';
import type { WordTableBorderMode } from './word-table-border-tool.js';
import { openWordTableBorderPanel, wordTableBorderSplit, type WordTablePen, type WordPreviewTableBorder } from './word-table-border-panel.js';

const marginSides = [
  ['top', ['上边距（pt）', 'Top margin (pt)']], ['right', ['右边距（pt）', 'Right margin (pt)']],
  ['bottom', ['下边距（pt）', 'Bottom margin (pt)']], ['left', ['左边距（pt）', 'Left margin (pt)']],
] as const;
const directions: readonly OfficeOption[] = [
  ['lrTb', ['横向', 'Horizontal']], ['tbRl', ['纵向', 'Vertical']],
  ['tbRlV', ['纵向直立', 'Vertical upright']], ['btLr', ['纵向反转', 'Vertical reversed']],
  ['tbLrV', ['纵向直立（从左向右）', 'Vertical upright (left to right)']],
];
const outerStyles: readonly OfficeOption[] = [
  ['single', ['单线', 'Single']], ['double', ['双线', 'Double']], ['thick', ['粗线', 'Thick']],
  ['dotted', ['点线', 'Dotted']], ['dashed', ['虚线', 'Dashed']], ['nil', ['无外边框', 'No outside border']],
];

export const wordTableSeparators: readonly OfficeOption[] = [
  ['tab', ['制表符', 'Tabs']], ['comma', ['逗号', 'Commas']], ['paragraph', ['段落', 'Paragraphs']], ['custom',['自定义','Custom']],
];
export function tableConversionPreview(tools:WordTools, input:()=>string[]|string[][], toTable:boolean) {
  return (form:HTMLFormElement,read:()=>Record<string,string>)=>{
    const content = input();
    const preview = element('div','word-table-conversion-preview');
    preview.setAttribute('aria-live','polite');
    const accept=form.querySelector<HTMLButtonElement>('button[type=submit]');
    if (!accept) return;
    accept.before(preview);
    const refresh = () => {
      const values = read();
      const split = values.separator === 'custom' ? values.custom : values.separator === 'comma' ? ',' : values.separator === 'paragraph' ? '\n' : '\t';
      accept.disabled=false;
      if (!split || split.length!==1 || values.separator==='custom' && /[\u0000-\u001f\ud800-\udfff]/u.test(split)) {
        accept.disabled=true;
        preview.textContent = tools.label(['请输入一个分隔字符','Enter one separator']);
        return;
      }
      const rows = content.map(row=>typeof row === 'string' ? (split==='\n' ? [row] : row.split(split)) : row);
      const width = rows.reduce((max,r)=>Math.max(max,r.length),0);
      const info = tools.label([rows.length+' 行 × '+width+' 列',rows.length+' rows × '+width+' columns']);
      preview.replaceChildren(element('strong','',info));
      const empty=rows.reduce((sum,row)=>sum+width-row.filter(value=>value!=='').length,0);
      if (empty) preview.append(element('div','',tools.label(['保留 '+empty+' 个空单元格','Retain '+empty+' empty cells'])));
      if (toTable && (width>63 || rows.length>1000 || rows.length*width>20000)) {
        accept.disabled=true;
        preview.append(element('div','',tools.label(['最多 63 列、1000 行和 20000 个单元格','Maximum 63 columns, 1000 rows and 20000 cells'])));
        return;
      }
      if (toTable) {
        const grid = element('table');
        for (const row of rows.slice(0,4)) {
          const tr=grid.insertRow();
          for(let index=0;index<Math.min(width,6);index++){
            const cell=tr.insertCell();
            cell.textContent=row[index]||' ';
            if(!row[index]) cell.setAttribute('aria-label',tools.label(['空单元格','Empty cell']));
          }
        }
        preview.append(grid);
      } else preview.append(element('pre','',rows.slice(0,4).map(r=>r.join(split).replaceAll('\t',' ⇥ ')).join('\n')));
      if (rows.length>4 || toTable && width>6) preview.append('…');
    };
    form.addEventListener('input',refresh);
    form.addEventListener('change',refresh);
    refresh();
    return ()=>{ form.removeEventListener('input',refresh); form.removeEventListener('change',refresh) };
  };
}

export const wordSortFields: OfficeField[] = [
  { id: 'order', label: ['顺序', 'Order'], options: [
    ['ascending', ['升序', 'Ascending']], ['descending', ['降序', 'Descending']],
  ] },
  { id: 'dataType', label: ['数据类型', 'Data type'], options: [
    ['text', ['文本', 'Text']], ['number', ['数字', 'Numbers']],
  ] },
];

function convertTableButton(tools:WordTools,table:Fields|undefined,anchor:'position'|'element'){
  return tools.form(['表格转换成文本', 'Convert table to text'], 'table-2', [
    { id: 'separator', label: ['分隔方式', 'Separator'], options: wordTableSeparators },
    { id: 'custom', label: ['自定义字符','Custom separator'], value:'|' },
  ], table ? fields=>({kind:'word.convertTableToText',tableId:stringValue(table.id),
    separator:stringValue(fields.separator==='custom'?fields.custom:fields.separator)}) : undefined,
  anchor,tableConversionPreview(tools,()=>records(table?.rows).map(row=>records(row.cells).map(cell=>
    records(cell.blocks).map(b=>stringValue(b.text)).join('\n'))),false));
}

export function wordInsertTablePicker(tools: WordTools, plan: ((rows: number, columns: number) => WordCommand<'word.insertTable'> & {paperOffset?:number}) | undefined,
  textToTable: () => HTMLButtonElement,palette:Fields,table?:Fields,draw?:()=>void) {
  const trigger = tools.action(['表格', 'Table'], 'table-2', anchor => {
    if (!plan&&!table) return;
    const panel = element('div', 'menu word-table-picker');
    const insertLabel = tools.label(['插入表格', 'Insert table']);
    panel.setAttribute('role', 'dialog');
    panel.setAttribute('aria-label', insertLabel);
    const caption = element('output', 'word-table-picker-size');
    caption.setAttribute('aria-live', 'polite');
    const grid = element('div', 'word-table-picker-grid');
    grid.setAttribute('role', 'grid');
    grid.setAttribute('aria-label', insertLabel);
    const rows = 8, columns = 24;
    grid.style.setProperty('--word-picker-columns',String(columns));
    const cells: HTMLButtonElement[][] = [];
    const describe = (row: number, column: number) => tools.label([
      row + ' 行 × ' + column + ' 列', row + ' rows × ' + column + ' columns',
    ]);
    const insert = (rows: number, columns: number, sizing:WordTableOptions={}) => {
      if(!plan)return;
      tools.app.popups.close();
      tools.app.act(() => tools.dispatch({...plan(rows, columns),...sizing}));
    };
    function preview(row: number, column: number) {
      if(!plan)return;
      caption.textContent = describe(row + 1, column + 1);
      cells.forEach((line, r) => line.forEach((cell, c) => {
        cell.toggleAttribute('data-preview', r <= row && c <= column);
        cell.tabIndex = row === r && column === c ? 0 : -1;
      }));
    }
    for (let r = 0; r < rows; r++) {
      const row = element('div', 'word-table-picker-row');
      row.setAttribute('role', 'row');
      const line: HTMLButtonElement[] = [];
      for (let c = 0; c < columns; c++) {
        const cell = element('button', 'word-table-picker-cell');
        cell.type = 'button';
        cell.disabled=!plan;
        cell.setAttribute('aria-label', describe(r + 1, c + 1));
        cell.addEventListener('click', () => insert(r + 1, c + 1));
        cell.setAttribute('role', 'gridcell');
        cell.addEventListener('pointerenter', () => preview(r, c));
        cell.addEventListener('focus', () => preview(r, c));
        cell.addEventListener('keydown', event => {
          if (event.isComposing) return;
          if (event.key === 'Enter' || event.key === ' ') {
            event.preventDefault();
            event.stopPropagation();
            cell.click();
            return;
          }
          const directions: Record<string, [number, number]> = {
            ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1],
          };
          const direction = directions[event.key];
          if (!direction) return;
          event.preventDefault();
          event.stopPropagation();
          const targetRow = Math.max(0, Math.min(rows - 1, r + direction[0]));
          const targetColumn = Math.max(0, Math.min(columns - 1, c + direction[1]));
          cells[targetRow]?.[targetColumn]?.focus();
        });
        line.push(cell);
        row.append(cell);
      }
      cells.push(line);
      grid.append(row);
    }
    const clearPreview=()=>{
      caption.textContent=insertLabel;
      for (const line of cells) for (const cell of line) cell.removeAttribute('data-preview');
    };
    grid.addEventListener('pointerleave',clearPreview);
    grid.addEventListener('focusout',event=>{
      if (!(event.relatedTarget instanceof Node) || !grid.contains(event.relatedTarget)) clearPreview();
    });
    const more = button(tools.label(['更多行列', 'More rows and columns']), () => {
      const form = element('form', 'word-table-dimensions');
      const dimensions = ([
        [tools.label(['行数', 'Rows']), '1000'],
        [tools.label(['列数', 'Columns']), '63'],
      ] as const).map(([label, maximum]) => {
        const control = input(label, '3', 'number');
        control.placeholder = '';
        control.min = '1';
        control.max = maximum;
        control.required = true;
        form.append(field(label, control));
        return control;
      });
      const mode=element('select');
      const modeLabel=tools.label(['自动调整','AutoFit behavior']);
      mode.setAttribute('aria-label',modeLabel);
      mode.append(new Option(tools.label(['默认列宽','Default column width']),'default'),
        new Option(tools.label(['固定列宽','Fixed column width']),'fixed'),
        new Option(tools.label(['根据内容调整','AutoFit to contents']),'contents'),
        new Option(tools.label(['根据窗口调整','AutoFit to window']),'window'));
      const widthLabel=tools.label(['列宽（厘米）','Column width (cm)']);
      const width=input(widthLabel,'2.5','number');
      width.min='.01'; width.max='55.87'; width.step='.01'; width.required=true;
      const widthRow=field(widthLabel,width);
      const sync=()=>{ width.disabled=widthRow.hidden=mode.value!=='fixed' };
      mode.onchange=sync;
      sync();
      const cancel=button(tools.label(['取消','Cancel']),()=>tools.app.popups.close());
      cancel.type='button';
      cancel.textContent=tools.label(['取消','Cancel']);
      const confirm = element('button', 'primary-button', tools.app.tr('confirm'));
      confirm.type = 'submit';
      form.append(field(modeLabel,mode),widthRow,cancel,confirm);
      form.addEventListener('submit', event => {
        event.preventDefault();
        if (!form.reportValidity()) return;
        insert(itemAt(dimensions, 0).valueAsNumber, itemAt(dimensions, 1).valueAsNumber,
          mode.value==='default'?{}:{tableSizing:mode.value==='contents'||mode.value==='window'?mode.value:'fixed',...(mode.value==='fixed'?{columnWidth:width.valueAsNumber*72/2.54}:{})});
      });
      panel.dataset.customDimensions = '';
      panel.replaceChildren(form);
      itemAt(dimensions, 0).focus({ preventScroll: true });
    }, undefined, 'word-table-picker-more');
    more.disabled=!plan;
    const convert = textToTable(),toText=convertTableButton(tools,table,'position');
    for(const item of [convert,toText])item.classList.add('word-table-picker-more');
    panel.append(caption, grid, more);
    if(plan)panel.append(insertTableGallery(tools,palette,insert));
    if(plan&&draw)panel.append(button(tools.label(['绘制表格','Draw table']),draw,undefined,'word-table-picker-more'));
    panel.append(convert,toText);
    tools.app.popups.open(anchor.getBoundingClientRect(), panel);
    clearPreview();
    (plan?cells[0]?.[0]:toText)?.focus();
  }, { disabled: !plan&&!table });
  trigger.setAttribute('aria-haspopup', 'dialog');
  return trigger;
}

function cellStructureActions(target: WordSelection) {
  const tableId = stringValue(target.table?.id);
  const rowId = stringValue(target.row?.id);
  const cellId = stringValue(target.cell?.id);
  const range = target.cellRange;
  const multiple = range && range.startCellId !== range.endCellId;
  const region = multiple ? wordTableMergeTarget(target) : undefined;
  const cells = multiple ? region?.cells ?? [] : target.cell ? [target.cell] : [];
  const tableRows = records(target.table?.rows);
  const rows = region ? tableRows.slice(region.top,region.bottom + 1)
    : tableRows.filter(row=>records(row.cells).some(cell=>cells.includes(cell)));
  const rowCommands = rows.length < tableRows.length ? [...rows].reverse().map(row => ({
    kind:'word.deleteTableRow' as const,tableId,rowId:stringValue(row.id),
  })) : [];
  const columns = new Map<number,string>();
  const span = (c:Fields) => Math.max(1,numeric(c.colSpan));
  const width = Math.max(0,...tableRows.map(row=>records(row.cells).reduce((end,cell)=>
    Math.max(end,numeric(cell.gridColumnIndex)+span(cell)),0)));
  for (const cell of cells) {
    if (span(cell)===1) columns.set(numeric(cell.gridColumnIndex),stringValue(cell.id));
  }
  // A caret inside a horizontal merge addresses the leading grid column.
  // A dragged rectangle must own whole cells to avoid deleting an unrelated band.
  if (!multiple && target.cell) columns.set(numeric(target.cell.gridColumnIndex), stringValue(target.cell.id));
  const columnCommands = columns.size < width && (!multiple || cells.every(cell=>span(cell)===1))
    ? [...columns].sort(([a],[b])=>b-a).map(([,id])=>({kind:'word.deleteTableColumn' as const,tableId,cellId:id})) : [];
  const deletion = (commands:WordDocumentEditCommand[], axis:'row'|'column') => {
    if (commands.length) return changes(commands);
    if (!multiple && rowId && cellId && (axis === 'row' ? tableRows.length : width) === 1) {
      return {kind:'word.deleteLastTableBand' as const,tableId,axis,rowId,cellId};
    }
    return undefined;
  };
  return [
    [['上方插入行', 'Insert row above'], 'rows-2', tableId && rowId
      ? { kind: 'word.insertTableRow' as const, tableId, referenceRowId: rowId, position: 'before' as const } : undefined],
    [['下方插入行', 'Insert row below'], 'rows-3', tableId && rowId
      ? { kind: 'word.insertTableRow' as const, tableId, referenceRowId: rowId, position: 'after' as const } : undefined],
    [['删除行', 'Delete row'], 'trash-2', deletion(rowCommands,'row')],
    [['左侧插入列', 'Insert column left'], 'columns-2', tableId && cellId
      ? { kind: 'word.insertTableColumn' as const, tableId, referenceCellId: cellId, gridOffset: 0 } : undefined],
    [['右侧插入列', 'Insert column right'], 'columns-3', tableId && cellId
      ? { kind: 'word.insertTableColumn' as const, tableId, referenceCellId: cellId, gridOffset: Math.max(1, numeric(target.cell?.colSpan)) } : undefined],
    [['删除列', 'Delete column'], 'trash-2', deletion(columnCommands,'column')],
  ] as const;
}

function tableInsertMenu(tools:WordTools, target:WordSelection, disabled:boolean,
  insertCell:(anchor:HTMLElement)=>void) {
  const choices=cellStructureActions(target).filter(([, ,command])=>command?.kind==='word.insertTableRow'||command?.kind==='word.insertTableColumn');
  const control=tools.action(['插入','Insert rows or columns'],'table-2',anchor=>{
    const panel=element('div','menu word-table-insert-menu');
    panel.setAttribute('role','dialog');
    panel.setAttribute('aria-label',tools.label(['插入行或列','Insert rows or columns']));
    for (const [caption,,command] of choices) {
      if (!command) continue;
      const label=tools.label(caption);
      const count=input(tools.label([caption[0]+'数量',caption[1]+' count']),'1','number');
      count.min='1'; count.step='1'; count.required=true;
      count.max=command.kind==='word.insertTableColumn' ? '63' : '1000';
      count.style.inlineSize='5em';
      const row=element('div');
      row.style.cssText='display:flex;align-items:center;gap:8px;padding:2px 6px';
      const add=button(label,()=>{
        if (!count.reportValidity()) return;
        const n=count.valueAsNumber;
        tools.app.popups.close();
        tools.app.act(()=>tools.dispatch(changes(Array.from({length:n},()=>({...command})))));
      });
      add.style.cssText='flex:1;text-align:start';
      count.addEventListener('keydown',e=>{
        if (e.key==='Enter' && !e.isComposing) { e.preventDefault();add.click() }
      });
      row.append(add,count);
      panel.append(row);
    }
    panel.append(button(tools.label(['插入单元格…','Insert cells…']),()=>{
      tools.app.popups.close();
      insertCell(anchor);
    }));
    tools.app.popups.open(anchor,panel);
  },{disabled:disabled||!choices.length});
  control.setAttribute('aria-haspopup','dialog');
  return control;
}

function showTableShift(tools:WordTools,target:WordSelection,anchor:HTMLElement,initial='insertRight') {
    const table=target.table;
    if (!table || !target.cell || !target.row) return;
    const rowId=stringValue(target.row.id), cellId=stringValue(target.cell.id), rows=records(table.rows);
    const whole=cellStructureActions(target);
    const plan=(direction:string)=>{
      const index=['row','column','removeRow','removeColumn'].indexOf(direction);
      if (index>=0) return itemAt(whole, itemAt([0,3,2,5], index))[2];
      const row = rows.findIndex(candidate=>candidate.id===rowId);
      const alongRow = direction==='insertRight' || direction==='deleteLeft';
      const width=records(table.columns).length || Math.max(...rows.map(r=>records(r.cells).reduce((sum,c)=>sum+Math.max(1,numeric(c.colSpan)),0)));
      const blocked = row<0 || rows.some((r,i)=>{
        const members=records(r.cells);
        const affected=alongRow ? i===row : i>=row;
        return numeric(r.gridBefore) || numeric(r.gridAfter) ||
          members.reduce((sum,c)=>sum+Math.max(1,numeric(c.colSpan)),0)!==width ||
          affected && members.some(c=>numeric(c.colSpan)>1 || !!c.verticalMerge || numeric(c.rowSpan)>1);
      });
      return blocked ? undefined : {kind:'word.reshapeTable' as const,tableId:stringValue(table.id),action:direction,cellId};
    };
    openWordSettings(tools,anchor,['插删单元格','Insert or delete cells'],[{name:['移位','Shift'],fields:[
      {key:'direction',title:['补位方式','Direction'],value:initial,options:opt(
        ['insertRight','插入，右移单元格','Insert and shift right'],['insertDown','插入，下移单元格','Insert and shift down'],
        ['deleteLeft','删除，左移单元格','Delete and shift left'],['deleteUp','删除，上移单元格','Delete and shift up'],
        ['row','插入整行','Insert row'],['column','插入整列','Insert column'],['removeRow','删除整行','Delete row'],['removeColumn','删除整列','Delete column'])},
    ]}], d=>plan(d.direction ?? initial),(node,d)=>{
      const allowed=!!plan(d.direction ?? initial);
      const submit=node.closest('form')?.querySelector<HTMLButtonElement>('button[type=submit]');
      if(submit) submit.disabled=!allowed;
      node.textContent=tools.label(!allowed ? !['row','column','removeRow','removeColumn'].includes(d.direction ?? initial) ?
        ['移位区域含合并或缺失单元格，请选择整行或整列操作。','Select an entire row or column for a merged or incomplete grid.']:
        ['表格至少需要保留一行和一列。','At least one row and column must remain.'] :
        d.direction==='insertRight'?['行末增加一列，其余行末补空格。','Append a column and pad the other rows.']:
        d.direction==='insertDown'?['表尾增加一行，其余列底部补空格。','Append a row and pad the other columns.']:
        d.direction==='deleteLeft'?['右侧单元格向左移动，行末补空单元格。','Shift cells left and pad the row end.']:
        d.direction==='deleteUp'?['下方单元格向上移动，列底补空单元格。','Shift cells up and pad the column end.']:
        d.direction==='row'?['在当前行上方插入整行。','Insert a row above this one.']:
        d.direction==='column'?['在当前列左侧插入整列。','Insert a column to the left.']:
        d.direction==='removeRow'?['删除当前行及其内容。','Delete this row and its contents.']:
        ['删除当前列及其内容。','Delete this column and its contents.']);
    });
}

function cellAlignmentChoices(tableId:string,cells:Fields[],enabled:boolean) {
  const result: { caption: Caption; vertical: 'top' | 'center' | 'bottom'; glyph: string; selected: boolean; command?: WordCommand<'document.batch'> }[]=[];
  const paragraphs=cells.flatMap(cell=>records(cell.blocks).filter(p=>p.type==='paragraph'));
  for (const [v,zhV] of [['top','顶端'],['center','垂直居中'],['bottom','底端']] as const) {
    for (const [h,zhH] of [['left','左对齐'],['center','居中'],['right','右对齐']] as const) {
      const selected=cells.length>0 && cells.every(c=>(c.verticalAlign??'top')===v) &&
        paragraphs.every(p=>(object(p.paragraphFormat).alignment??'left')===h);
      const command=enabled && paragraphs.length ? {kind:'document.batch' as const,commands:[
        ...cells.map(cell=>({kind:'word.setTableCellProperties' as const,tableId,cellId:stringValue(cell.id),properties:{verticalAlign:v}})),
        ...paragraphs.map(p=>({kind:'word.setParagraphFormat' as const,paragraphId:stringValue(p.id),paragraphFormat:{alignment:h}})),
      ]} : undefined;
      result.push({caption:[zhV+zhH,v+' '+h],vertical:v,glyph:'align-'+h,selected,...optionalField('command', command)});
    }
  }
  return result;
}

export function wordTableContextMenu(tools:WordTools,target:WordSelection,anchor:HTMLElement,readOnly:boolean,commands:WordMenuEntry[]){
  const table=tools.label(['表格','Table']);
  const branch=(caption:Caption,icon:string)=>{
    const label=tools.label(caption);
    const children=commands.filter(item=>item.section===table && item.group===label &&
      item.label!==tools.label(['表格自动布局','AutoFit options']));
    return {label,icon,children,disabled:readOnly||!children.some(item=>!item.disabled),run:()=>{}};
  };
  const command=(caption:Caption,title:Caption,icon:string,section=table)=>{
    const item=commands.find(candidate=>candidate.section===section && candidate.label===tools.label(caption));
    return {label:tools.label(title),icon,disabled:readOnly||!item||item.disabled===true,run:()=>item?.run()};
  };
  const single=!target.cellRange || target.cellRange.startCellId===target.cellRange.endCellId;
  const disabled=readOnly || !single || !target.row || !target.cell;
  const cells=single && target.cell ? [target.cell] : wordTableMergeTarget(target)?.cells ?? [];
  const alignment=cellAlignmentChoices(stringValue(target.table?.id),cells,!readOnly)
    .map(option=>({...tools.item(option.caption,option.command,option.glyph),checked:option.selected}));
  const insert=cellStructureActions(target).filter(([, ,command])=>command?.kind==='word.insertTableRow'||command?.kind==='word.insertTableColumn')
    .map(([caption,glyph,command])=>tools.item(caption,command,glyph));
  return [
    {label:tools.label(['插入','Insert']),icon:'table-2',children:insert,disabled:readOnly||!insert.length,run:()=>{}},
    {label:tools.label(['拆分单元格…','Split cells…']),icon:'split',disabled,run:()=>{
      const columns=Math.max(1,numeric(target.cell?.colSpan));
      openWordSettings(tools,anchor,['拆分单元格','Split cells'],[{name:['拆分','Split'],fields:[
        {key:'columns',title:['列数','Columns'],type:'number',value:columns>1?columns:2,min:1,max:Math.max(16,columns),step:1},
        {key:'rows',title:['行数','Rows'],type:'number',value:1,min:1,max:16,step:1},
      ]}],d=>({kind:'word.splitTableCell' as const,tableId:stringValue(target.table?.id),cellId:stringValue(target.cell?.id),rows:Number(d.rows),columns:Number(d.columns)}),
      (node,d)=>{
        const submit=node.closest('form')?.querySelector<HTMLButtonElement>('button[type=submit]');
        if(submit)submit.disabled=Number(d.columns)*Number(d.rows)<2;
        node.textContent=tools.label(['原文字保留在左上格','Text stays in the top left cell.']);
      });
    }},
    {label:tools.label(['删除单元格…','Delete cells…']),icon:'trash-2',disabled,run:()=>showTableShift(tools,target,anchor,'deleteLeft')},
    branch(['自动调整','AutoFit'],'move-horizontal'),
    branch(['拆分表格','Split table'],'table-columns-split'),
    command(directionTitle,['文字方向…','Text direction…'],'text-cursor'),
    command(['项目符号和编号…','Bullets and numbering…'],['项目符号和编号…','Bullets and numbering…'],'list-ordered',tools.label(['格式','Format'])),
    command(['表格样式选项','Table style options'],['更多表格样式','More table styles'],'table-properties'),
    {label:tools.label(['单元格对齐方式','Cell alignment']),icon:'align-center',disabled:readOnly||!cells.length,
      ...optionalField('shortcut',alignment.find(item=>item.checked)?.label),children:alignment,run:()=>{}},
  ];
}

export function wordTableContextActions(tools: WordTools, target: WordSelection) {
  const range = target.cellRange;
  if (range && range.startCellId !== range.endCellId && !wordTableMergeTarget(target)) {
    return [{label:tools.label(['请选择完整的矩形区域，不能切穿合并格或跳过缺失格','Select a full rectangle without partial merges or missing cells']),
      disabled:true,run:()=>{}}];
  }
  return cellStructureActions(target).filter(([, , command]) => command)
    .map(([caption, glyph, command]) => tools.item(caption, command, glyph));
}

export function wordTableMergeTarget(target: WordSelection) {
  const range = target.cellRange;
  const tableId = stringValue(target.table?.id);
  if (!range || !tableId || range.startCellId === range.endCellId) return;
  const grid = records(target.table?.rows).map(row => records(row.cells).map(cell => {
    const start = numeric(cell.gridColumnIndex);
    return { cell, start, end: start + Math.max(1, numeric(cell.colSpan)) };
  }));
  const rowOf = (id: string) => grid.findIndex(row => row.some(item => item.cell.id === id));
  const firstRow = rowOf(range.startCellId), lastRow = rowOf(range.endCellId);
  const first = grid[firstRow]?.find(item => item.cell.id === range.startCellId);
  const last = grid[lastRow]?.find(item => item.cell.id === range.endCellId);
  if (!first || !last) return;
  const top = Math.min(firstRow, lastRow), bottom = Math.max(firstRow, lastRow);
  const left = Math.min(first.start, last.start), right = Math.max(first.end, last.end);
  const rows = grid.slice(top, bottom + 1).map(row => row.filter(item => item.start < right && left < item.end));
  if (rows.some(row => row[0]?.start !== left || row.at(-1)?.end !== right
    || row.reduce((width, item) => width + item.end - item.start, 0) !== right - left)) return;
  const head = itemAt(rows, 0);
  if (head.some(item => item.cell.verticalMerge === 'continue')) return;
  const tail = itemAt(rows, rows.length - 1);
  if (grid[bottom + 1]?.some(item => item.cell.verticalMerge === 'continue' && tail.some(prior =>
    prior.start === item.start && prior.end === item.end && ['continue', 'restart'].includes(String(prior.cell.verticalMerge))))) return;
  const primary = head[0]?.cell.id;
  if (typeof primary === 'string') return { primary, top, bottom, cells:rows.flat().map(item=>item.cell).filter(cell=>cell.verticalMerge!=='continue'), command: { kind: 'word.mergeTableCells' as const, tableId, startCellId:range.startCellId, endCellId:range.endCellId, cellIds:rows.flat().map(item=>stringValue(item.cell.id)) } };
  return undefined;
}

export function wordTableSelectionToolbar(tools: WordTools, target: WordSelection, word: Fields,
  preview: WordPreviewTableBorder, pen:WordTablePen): HTMLElement | undefined {
  const table = target.table;
  if (!table || !target.cellRange) return;
  const tableId = stringValue(table.id);
  const toolbar = element('div', 'word-selection-toolbar word-table-selection-toolbar');
  toolbar.setAttribute('role', 'toolbar');
  toolbar.setAttribute('aria-label', tools.label(['表格快捷工具', 'Table quick tools']));
  toolbar.addEventListener('pointerdown', event => event.preventDefault());
  const paint=wordTablePaintButtons(tools,target,word,pen,true);
  toolbar.append(paint.bucket,paint.edges);
  const styles = records(word.styles).filter(style => style.type === 'table' && typeof style.id === 'string');
  const merge = tools.command(['合并单元格', 'Merge cells'], 'combine', wordTableMergeTarget(target)?.command, { compact: true });
  merge.dataset.hint = tools.label(merge.disabled ? ['请选择完整的矩形区域', 'Select a complete rectangular range'] : ['合并单元格', 'Merge cells']);
  if (merge.disabled) merge.setAttribute('aria-description',merge.title = merge.dataset.hint);
  toolbar.append(tools.menu(['表格样式', 'Table style'], 'table-properties', styles.map(style => ({
    label: String(style.name ?? style.id), checked: table.styleId === style.id,
    run: () => tools.app.act(() => tools.dispatch({ kind: 'word.setTableProperties', tableId, properties: { styleId: stringValue(style.id) } })),
  })), true, 'position'),
  tools.action(['表格边框', 'Table borders'], 'square', anchor => openWordTableBorderPanel(tools, anchor, table, preview, pen),
    { compact: true }), merge);
  if (target.cellRange.startCellId===target.cellRange.endCellId || wordTableMergeTarget(target)) {
    const bands=cellStructureActions(target);
    const items=(remove:boolean)=>bands.filter(([, ,cmd])=>cmd &&
      (cmd.kind==='word.deleteTableRow'||cmd.kind==='word.deleteTableColumn'||cmd.kind==='word.deleteLastTableBand')===remove)
      .map(([caption,glyph,cmd])=>tools.item(caption,cmd,glyph));
    toolbar.append(tools.menu(['插入','Insert'],'table-2',items(false),true,'position'),
      tools.menu(['删除','Delete'],'trash-2',items(true),true,'position'));
  }
  return toolbar;
}

export function wordTableRibbon(tools: WordTools, target: WordSelection, readOnly: boolean,
  drawing?: { pen: WordTablePen; mode?: WordTableBorderMode; toggle: (mode: WordTableBorderMode) => void; preview: WordPreviewTableBorder },
  holdTarget?: () => (() => void) | undefined, word:Fields={}, selectPart?:WordWorkbench['selectWordTablePart'],toggleCells?:()=>void) {
  const table = target.table;
  if (!table) return;
  const tableId = stringValue(table.id);
  const rowId = stringValue(target.row?.id);
  const cellId = stringValue(target.cell?.id);
  const cellCommand = (properties: WordTableCellPropertiesEdit) => ({ kind: 'word.setTableCellProperties' as const, tableId, cellId, properties });
  const split = { kind: 'word.splitTableCell' as const, tableId, cellId };
  const merged = numeric(target.cell?.colSpan) > 1 || target.cell?.verticalMerge === 'restart';
  const margins = object(target.cell?.margins);
  const currentFill = String(object(target.cell?.shading).fill ?? '');
  const fill = /^#[0-9a-f]{6}$/iu.test(currentFill) ? currentFill : '#ffffff';
  const rows = records(table.rows);
  const layout = !readOnly;
  const measuredColumns = target.tableMetrics?.columns;
  const fixed = table.layout === 'fixed';
  const preferred = object(table.width);
  const fitWindow = !fixed && preferred.type === 'percent' && preferred.value === 100;
  const range = target.cellRange;
  const matchingRow = (id: unknown) => rows.find(row => records(row.cells).some(cell => cell.id === id));
  const firstRow = range && matchingRow(range.startCellId);
  const lastRow = range && matchingRow(range.endCellId);
  const bounds = (id: unknown) => records(matchingRow(id)?.cells).find(cell => cell.id === id);
  const firstColumn = bounds(range?.startCellId ?? cellId);
  const lastColumn = bounds(range?.endCellId ?? cellId);
  const left = Math.min(numeric(firstColumn?.gridColumnIndex), numeric(lastColumn?.gridColumnIndex));
  const right = Math.max(numeric(firstColumn?.gridColumnIndex) + Math.max(1, numeric(firstColumn?.colSpan)),
    numeric(lastColumn?.gridColumnIndex) + Math.max(1, numeric(lastColumn?.colSpan)));
  const currentOuter = object(object(table.borders).top);
  const authoredOuter = String(currentOuter.style ?? '');
  const borderStyle = outerStyles.some(([id]) => id === authoredOuter) ? authoredOuter : 'single';
  const borderColor = /^#[0-9a-f]{6}$/iu.test(String(currentOuter.color)) ? String(currentOuter.color) : '#405A73';
  const hasMerges = rows.some(r=>records(r.cells).some(c=>numeric(c.colSpan)>1 || !!c.verticalMerge || numeric(c.rowSpan)>1));
  const ragged = hasMerges || rows.some(row=>records(row.cells).length!==records(rows[0]?.cells).length || numeric(row.gridBefore) || numeric(row.gridAfter));
  const grid = element('div','word-table-alignments');
  grid.setAttribute('role','group');
  grid.setAttribute('aria-label',tools.label(['单元格对齐','Cell alignment']));
  const region = wordTableMergeTarget(target);
  const cells = range && range.startCellId!==range.endCellId ? region?.cells ?? [] : target.cell ? [target.cell] : [];
  const directionsInRange = new Set(cells.map(c=>wordTableDirectionOption(c.textDirection)));
  const direction = directionsInRange.size === 1 ? itemAt([...directionsInRange], 0) : '';
  const propertiesForCells = (properties:WordTableCellPropertiesEdit) => cells.map(cell=>({...cellCommand(properties),cellId:stringValue(cell.id)}));
  for (const option of cellAlignmentChoices(tableId,cells,layout)) {
    const control = tools.command(option.caption, option.glyph, option.command, {pressed:option.selected,compact:true});
    control.dataset.vertical = option.vertical;
    grid.append(control);
  }
  const showShift=(anchor:HTMLElement,initial='insertRight')=>showTableShift(tools,target,anchor,initial);
  const shifts=tools.action(['插删单元格','Insert or delete cells'],'table',anchor=>showShift(anchor),{disabled:!layout || !cellId || !!range});
  const multiCell = range && range.startCellId !== range.endCellId;
  const wholeTable = !ragged && region && region.cells.length === rows.reduce((n,row)=>n+records(row.cells).length,0);
  const reshape = (action:string): WordCommand<'word.reshapeTable'> | undefined => !layout || !cellId || multiCell && !(action==='transpose' && wholeTable)
    ? undefined : {kind:'word.reshapeTable',tableId,action,cellId};
  const invalidRange = multiCell && !cells.length;
  const explain = (control: HTMLButtonElement, caption: Caption) => {
    if (control.disabled) {
      const reason = tools.label(readOnly ? ['文档保护或修订限制此操作','Unavailable under protection or change tracking']
        : invalidRange ? ['选区穿过合并单元格或缺少单元格，请选择完整矩形','Select a complete rectangle without partial merges or missing cells'] : caption);
      control.dataset.hint = control.title = reason;
      control.setAttribute('aria-description',reason);
    }
    return control;
  };
  const structures = cellStructureActions(target).map(([caption, glyph, command]) => {
    // A single spanning cell represents as many tracks as its grid span.
    // Keep the reference and offset fixed so the entire band is inserted
    // outside that cell in one edit. The count picker has its own size.
    const copies = !multiCell && command?.kind === 'word.insertTableColumn' ? numeric(target.cell?.colSpan) : 1;
    const change = copies > 1 ? copies <= 63 && command ? changes(Array.from({length:copies},()=>({...command}))) : undefined : command;
    return explain(tools.command(caption,glyph,layout && !invalidRange ? change : undefined),
      ['请保留至少一行一列，删除列需选中未合并的列','Keep at least one row and column. Select unmerged columns to delete.']);
  });
  const index = rows.findIndex(row=>row.id === rowId);
  const selectedRows = region ? rows.slice(region.top,region.bottom+1) : !multiCell && target.row ? [target.row] : [];
  const rowProperty = (property:'repeatHeader'|'cantSplit',value:boolean) => {
    const commands = selectedRows.filter(row=>!!row[property]!==value).map(row=>
      ({kind:'word.setTableRowProperties' as const,tableId,rowId:stringValue(row.id),properties:{[property]:value}}));
    return commands.length ? changes(commands) : undefined;
  };
  const header = selectedRows.length>0 && selectedRows.every(row=>row.repeatHeader);
  const breaks = selectedRows.length>0 && selectedRows.every(row=>!row.cantSplit);
  const canHeader = layout && selectedRows.length && index>=0 &&
    (header ? !rows[(region?.bottom ?? index)+1]?.repeatHeader : rows.slice(0,region?.top ?? index).every(row=>row.repeatHeader));
  const repeat = explain(tools.command(['重复标题行', 'Repeat header row'], 'heading',
    canHeader ? rowProperty('repeatHeader',!header) : undefined, {pressed:header}),
    ['标题行必须从首行连续选择，取消时请包含末条标题行','Select consecutive rows from the top. Include the last header row to turn this off.']);
  const breakRows = explain(tools.command(['允许行跨页', 'Allow row to break across pages'], 'wrap-text',
    layout ? rowProperty('cantSplit',breaks) : undefined, {pressed:breaks}),
    ['请选择要允许跨页的行','Select rows to allow page breaks']);
  if (selectedRows.some(row=>row.repeatHeader) && !header) repeat.setAttribute('aria-pressed','mixed');
  if (selectedRows.some(row=>!row.cantSplit) && !breaks) breakRows.setAttribute('aria-pressed','mixed');
  const canSplit = cellId && layout && !multiCell;
  const splitAcrossRow = records(target.row?.cells).some(cell=>cell.verticalMerge==='continue');
  const splitRow = explain(tools.command(['拆分表格', 'Split table'], 'table-columns-split',
    layout && rowId && rows[0]?.id !== rowId && !multiCell && !splitAcrossRow ? {kind:'word.splitTable',tableId,rowId} : undefined),
    splitAcrossRow ? ['拆分位置穿过纵向合并单元格，请选择其他行','Select a row outside a vertical merge']
    : ['在首行以下选择单个单元格','Select a single cell below the first row']);
  const irregular: Caption = ['合并或不规则表格需先拆开合并格并补齐网格','Unmerge cells and complete the table grid first'];
  const cut = numeric(target.cell?.gridColumnIndex);
  const columnBoundary = !splitAcrossRow && rows.every(row=>{
    const cells=records(row.cells);
    return !numeric(row.gridBefore) && !numeric(row.gridAfter) &&
      cells.some(cell=>numeric(cell.gridColumnIndex)===cut);
  });
  const splitColumn = explain(tools.command(['按列拆表','Split at column'],'table-columns-split',
    cut>0 && columnBoundary ? reshape('splitColumn'):undefined),
    !columnBoundary ? ['请在每行都有分界的列上拆分，并避开纵向合并续行','Choose a boundary present in all rows outside a vertical merge continuation']
      : ['请选择第二列及以后的单个单元格','Select a single cell after the first column']);
  const transform = !ragged && rows.length<=63 ? reshape('transpose') : undefined;
  const transpose = explain(tools.action(['行列互换','Transpose table'],'arrow-left-right',anchor=>{
    if (!transform) return;
    const source=rows.map(row=>records(row.cells));
    const look=object(table.look);
    openWordSettings(tools,anchor,['行列互换','Transpose table'],[{name:['互换预览','Transpose preview'],fields:[
      flag('repeatHeader',['跨页重复新首行（原首列）','Repeat the new first row (original first column)'],rows[0]?.repeatHeader===true),
    ]}],v=>({...transform,repeatHeader:v.repeatHeader==='true'}),(frame,v)=>{
      const height=itemAt(source, 0).length,width=source.length;
      frame.classList.add('word-transpose-preview');
      frame.textContent=tools.label([height+' 行 × '+width+' 列，原首行移到首列',height+' rows × '+width+' columns. First row becomes first column.']);
      const grid=element('table');
      for(let row=0;row<height;row++){
        const tr=grid.insertRow();
        for(let col=0;col<width;col++){
          const original=itemAt(itemAt(source, col), row);
          const cell=tr.insertCell();
          cell.textContent=records(original.blocks).map(p=>stringValue(p.text)).join(' ');
          cell.title=(col+1)+','+(row+1)+' → '+(row+1)+','+(col+1)+' · '+cell.textContent;
          if(row===0 && (v.repeatHeader==='true'||look.firstColumn===true) || col===0 && look.firstRow===true) cell.className='word-transpose-label';
        }
      }
      frame.append(grid);
    });
  },{disabled:!transform}),
    ragged ? irregular : ['请选择不超过 63 行的整表或其中一个单元格','Select a table of up to 63 rows or a single cell in it']);
  const splitWidth = Math.max(1,numeric(target.cell?.colSpan));
  let splitHeight = 1;
  if (target.cell?.verticalMerge === 'restart' && index>=0) {
    while (records(rows[index+splitHeight]?.cells).some(c=>c.verticalMerge==='continue' &&
      numeric(c.gridColumnIndex)===left && Math.max(1,numeric(c.colSpan))===splitWidth)) splitHeight++;
  }
  const splitButton = tools.form(['拆分单元格', 'Split cell'], 'split', [
    { id: 'columns', label: ['拆分为几列', 'Split into columns'], type: 'number', value: String(merged?splitWidth:2) },
    { id: 'rows', label: ['拆分为几行', 'Split into rows'], type: 'number', value: String(splitHeight) },
  ], canSplit ? fields => ({ ...split, rows: Number(fields.rows), columns: Number(fields.columns) }) : undefined,
  'position',tableFormPreview(d=>{
    const r=Number(d.rows), c=Number(d.columns);
    const valid=[r,c].every(n=>Number.isSafeInteger(n)&&n>=1) && r*c>=2 &&
      r<=Math.max(16,splitHeight) && c<=Math.max(16,splitWidth);
    return {valid,message:tools.label(valid ?
      [r+' 行 × '+c+' 列，原文字保留在左上格',r+' rows × '+c+' columns. Text stays in the top left cell.'] :
      ['请输入 1 到 '+Math.max(16,splitHeight)+' 行、1 到 '+Math.max(16,splitWidth)+' 列，至少拆成两个单元格。',
        'Use 1–'+Math.max(16,splitHeight)+' rows and 1–'+Math.max(16,splitWidth)+' columns, yielding at least two cells.'])};
  }));
  explain(splitButton, ['请仅选择一个单元格进行拆分','Select a single cell to split']);
  const merge = tools.command(['合并单元格', 'Merge cells'], 'combine', readOnly ? undefined : region?.command);
  explain(merge,['请选择包含多个单元格的完整矩形','Select a complete rectangle with multiple cells']);
  return { ...tools.tab('table', ['表格工具', 'Table tools'],
    tools.group(['行和列', 'Rows and columns'], tools.rows(structures.slice(0, 3), structures.slice(3)),
      tools.rows([tableInsertMenu(tools,target,!layout||!!invalidRange,anchor=>showShift(anchor))],[
        wordTableSubmenu(tools,['删除','Delete rows or columns'],'trash-2',layout && !invalidRange ? [
          ['shift',{label:tools.label(['单元格…','Cells…']),disabled:!!range,run:()=>showShift(shifts,'deleteLeft')}],
          ...cellStructureActions(target).flatMap(([label,glyph,command],i)=>i===2||i===5?
            [[i===2?'row':'column',tools.item(label,command,glyph)] as const]:[]),
          ['table',tools.item(['表格','Table'],rowId && cellId ? {kind:'word.deleteTable',tableId,rowId,cellId} : undefined,'trash-2')],
        ]:[]),
      ]),
      wordTableSubmenu(tools,['选择','Select table parts'],'mouse-pointer-2',selectPart ? [...([
        ['cell',['单元格','Cell']],['column',['列','Column']],['row',['行','Row']],['table',['表格','Table']],
      ] as const).map(([scope,caption])=>[scope,{ label:tools.label(caption),run:()=>selectPart(scope) }] as const),
        ['rectangle',{label:tools.label(['虚框选择表格','Select table by rectangle']),disabled:!toggleCells||readOnly,run:()=>toggleCells?.()}],
      ] : [])),
    tools.group(['表格属性','Table properties'],tableSizeControls(tools,target,layout,cells),
      tools.action(['表格属性','Table properties'],'table-properties',anchor=>tableProperties(tools,target,anchor,target.cellRange ? undefined : holdTarget?.()),{disabled:!layout||!rowId||!cellId})),
    tools.group(['表格布局', 'Table layout'],merge,splitButton,repeat),
    tools.group(['单元格对齐','Cell alignment'],grid),
    tools.group(['边框工具', 'Border tools'],
      wordTableBorderSplit(tools,table,cells,layout ? drawing?.pen : undefined),
      tools.action(['绘制边框', 'Draw border'], 'pencil-line', () => drawing?.toggle('draw'),
        { disabled: readOnly || !drawing, pressed: drawing?.mode === 'draw' }),
      tools.action(['擦除边框', 'Erase border'], 'eraser', () => drawing?.toggle('erase'),
        { disabled: readOnly || !drawing, pressed: drawing?.mode === 'erase' }),
      tools.action(['表格边框面板', 'Table borders panel'], 'square', anchor => {
        if (drawing) openWordTableBorderPanel(tools, anchor, table, drawing.preview, drawing.pen);
      }, { disabled: readOnly || !drawing })),
    tools.group(['尺寸和分页', 'Size and pagination'], tools.rows([
      splitRow,
      breakRows,
      wordTableSubmenu(tools,['自动调整', 'AutoFit'], 'move-horizontal', layout ? [
        ['contents',{ ...tools.item(['根据内容调整', 'AutoFit contents'], {kind:'word.autoFitTable',tableId,mode:'contents'}),
          checked: !fixed && preferred.type === 'auto', shortcut: tools.label(['重新计算列宽','Recalculate widths']) }],
        ['window',{ ...tools.item(['根据窗口调整', 'AutoFit window'], {kind:'word.autoFitTable',tableId,mode:'window',...optionalField('measuredColumns',measuredColumns)}),
          checked: fitWindow, shortcut: tools.label(['保留列宽比例','Keep proportions']) }],
        ['fixed',{ ...tools.item(['固定列宽', 'Fixed column widths'], measuredColumns?.length
          ? {kind:'word.autoFitTable',tableId,mode:'fixed',measuredColumns} : undefined), checked: fixed }],
      ] : []),
    ], [
      tools.command(['平均分布行', 'Distribute rows'], 'align-vertical-space-around', layout && region && firstRow && lastRow && firstRow !== lastRow
        ? {kind:'word.distributeTableRows',tableId,startRowId:stringValue(firstRow.id),endRowId:stringValue(lastRow.id),...optionalField('measuredRows',target.tableMetrics?.rows)} : undefined),
      tools.command(['平均分布列', 'Distribute columns'], 'align-horizontal-space-around', layout && region && firstColumn && lastColumn && right - left > 1
        ? {kind:'word.distributeTableColumns',tableId,startCellId:stringValue(firstColumn.id),endCellId:stringValue(lastColumn.id),...optionalField('measuredColumns',target.tableMetrics?.columns)} : undefined),
      tools.form(['表格外边框', 'Outside table borders'], 'square', [
        { id: 'style', label: ['线型', 'Line style'], value: borderStyle, options: outerStyles },
        { id: 'size', label: ['线宽（pt）', 'Line width (pt)'], type: 'number', value: String(numeric(currentOuter.size) || .75) },
        { id: 'color', label: ['边框颜色', 'Border color'], type: 'color', value: borderColor },
      ], layout ? fields => ({kind:'word.setTableOuterBorders',tableId,border:{style:fields.style??'single',size:Number(fields.size),...optionalField('color',fields.color)}}) : undefined),
    ])),
    tools.group(['单元格', 'Cell'],
      tools.form(['单元格边距', 'Cell margins'], 'box-select', marginSides.map(([id, label]) => ({
        id, label: label, type: 'number', value: String(numeric(margins[id])),
      })), layout && cells.length ? fields => changes(propertiesForCells({
        margins: Object.fromEntries(marginSides.map(([id]) => [id, Number(fields[id])])),
      })) : undefined),
      wordColorPicker(tools,word,currentFill,layout && cells.length ? choice=>{
        tools.app.act(()=>tools.dispatch(changes(propertiesForCells({shading:wordShadingColor(choice)}))));
      } : undefined,undefined,target.cellRange?undefined:holdTarget,false,'cell'),
      tools.form(['单元格底纹', 'Cell shading'], 'paint-bucket', [
        { id: 'mode', label: ['填充方式', 'Fill'], value: 'solid', options: [
          ['solid', ['纯色填充', 'Solid fill']], ['none', ['无填充', 'No fill']],
        ] },
        { id: 'color', label: ['底纹颜色', 'Shading color'], type: 'color', value: fill },
      ], layout && cells.length ? fields => ({kind:'document.batch',commands:propertiesForCells({
        // Removing direct shading lets the table style paint banded rows again.
        shading: fields.mode === 'none' ? null : { pattern: 'clear', fill: fields.color ?? fill },
      })}) : undefined),
      tools.action(directionTitle,'text-cursor',owner=>wordDirectionDialog(tools,owner,'cell',direction,directions,
        textDirection=>changes(propertiesForCells({textDirection})),target.cellRange?undefined:holdTarget?.()),
        {disabled:!layout||target.webLayout||!cells.length}),
      tools.select(['单元格文字方向', 'Cell text direction'], direction,
        direction ? directions : [['',['混合','Mixed']],...directions], layout && !target.webLayout && cells.length ? value => {
        if(value) tools.app.act(() => tools.dispatch({kind:'document.batch',commands:propertiesForCells({textDirection:value})}));
      } : undefined)),
    tools.group(['表格结构','Table structure'],tools.rows([shifts,splitColumn],[transpose])),
    tools.group(['表格数据', 'Table data'], ragged ? tools.action(['按列排序','Sort table by column'],'arrow-down-up',()=>
      tools.app.alert(tools.label(['表格中有合并后的单元格，无法排序。','Cannot sort a table with merged cells.'])),{disabled:!layout}) : tools.form(['按列排序', 'Sort table by column'], 'arrow-down-up', [
      { id: 'column', label: ['排序列', 'Sort column'], type: 'number', value: String(numeric(target.cell?.gridColumnIndex) + 1) },
      ...wordSortFields,
      {id:'headers',label:['标题行','Header row'],value:'auto',options:[['auto',['按原稿','As authored']],['first',['首行为标题','First row']],['none',['不含标题','No header']]]},
    ], layout ? fields => ({kind:'word.sortTableRows',tableId,column:Number(fields.column)-1,
      ...optionalField('order',fields.order), ...optionalField('dataType',fields.dataType),
      headers:fields.headers==='first'||fields.headers==='none'?fields.headers:'auto'}) : undefined,'position',tableFormPreview(d=>{
        const column=Number(d.column);
        const count=records(rows[0]?.cells).length;
        let first=0;
        if (d.headers==='first') first=1;
        else if (d.headers==='auto') while(rows[first]?.repeatHeader) first++;
        if (!Number.isInteger(column) || column<1 || column>count) return {valid:false,
          message:tools.label(['请输入 1 至 '+count+' 的列号','Enter a column from 1 to '+count])};
        if (first+1>=rows.length) return {valid:false,message:tools.label(['至少需要两行数据','At least two data rows are required'])};
        const range=(first+1)+'–'+rows.length;
        const message=tools.label(['第 '+range+' 行按第 '+column+' 列整行排序','Sort rows '+range+' by column '+column]);
        return {valid:true,message:message+'\n'+tools.label(['保留前 '+first+' 行，同值保持原顺序','Keep '+first+' header rows. Retain the order of ties.'])};
      })),
    convertTableButton(tools,layout?table:undefined,'element')),
  ), contextual: true };
}
