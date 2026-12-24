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
import { renderWordMath } from '@mokrew/document/ui/office-math';
import { renderWordInk } from '@mokrew/document/ui/word-ink';
import { button, element } from '@mokrew/workbench/ui/elements';
import { isList, numeric, object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import type { Caption } from '@mokrew/workbench/ui/values';

export function chartTableActions(tools:WordTools,drawing:Fields,anchor:HTMLElement) {
  const members=records(object(object(drawing.chart).userShapes).members);
  const unique=members.filter(m=>members.filter(other=>other.id===m.id).length===1);
  const actions=unique.filter(m=>m.table).map(member=>{
    const name=stringValue(member.name)||stringValue(member.id);
    const label=tools.label(['图表附表 '+name,'Chart table '+name]);
    return {label,icon:'table',run:()=>openTable(tools,drawing,member,anchor,label)};
  });
  for(const member of unique){
    const formulas=isList(member.equations)?member.equations:[];
    const parts=records(member.contentParts);
    if (!formulas.length && !parts.some(p=>p.ink)) continue;
    const name=stringValue(member.name)||stringValue(member.id);
    const label=tools.label(formulas.length?['图表公式 '+name,'Chart equation '+name]:['图表墨迹 '+name,'Chart ink '+name]);
    actions.push({label,icon:formulas.length?'sigma':'pen-line',run:()=>{
      const {panel,show}=chartPanel(tools,anchor,label);
      for (const paragraph of formulas){
        const line=element('div');
        line.style.whiteSpace='pre-wrap';
        for(const run of records(paragraph)){
          if (run.ast) {
            const math=renderWordMath(run);
            if (math) line.append(math);
          } else line.append(stringValue(run.text));
        }
        panel.append(line);
      }
      for(const item of parts.filter(p=>p.ink)){
        const {id,name,relationshipId}=item;
        const line=element('div');
        line.append(renderWordInk(item,label));
        if (!item.locked && parts.filter(p=>p.id===id).length===1) {
          line.append(button(tools.label(['移除墨迹 '+stringValue(name),'Remove ink '+stringValue(name)]),()=>{
            tools.app.popups.close();
            tools.app.act(()=>tools.dispatch({kind:'word.updateChart',drawingId:stringValue(drawing.drawingId),
              userShape:{id:stringValue(member.id),expectedName:stringValue(member.name),removeContent:{id:stringValue(id),name:stringValue(name),relationshipId:stringValue(relationshipId)}}}));
          },'eraser'));
        }
        panel.append(line);
      }
      show();
    }});
  }
  return actions;
}

function openTable(tools:WordTools,drawing:Fields,member:Fields,anchor:HTMLElement,label:string) {
  const source=object(member.table);
  const columns=records(source.columns),rows=records(source.rows);
  const {panel,show}=chartPanel(tools,anchor,label);
  const table=element('table');
  table.style.borderCollapse='collapse';
  const command=(label:Caption,glyph:string,operation:'moveRowUp'|'moveRowDown'|'insertColumn'|'copyRow',targetId:number,disabled:boolean)=>{
    const control=button(tools.label(label),()=>{
      tools.app.popups.close();
      tools.app.act(()=>tools.dispatch({kind:'word.updateChart',drawingId:stringValue(drawing.drawingId),
        userShape:{id:stringValue(member.id),expectedName:stringValue(member.name),table:{operation,targetId}}}));
    },glyph);
    control.disabled=disabled;
    return control;
  };
  const head=table.createTHead().insertRow();
  head.append(element('th','',tools.label(['行操作','Rows'])));
  columns.forEach((col,i)=>{
    const th=element('th','',tools.label(['第 '+(i+1)+' 列','Column '+(i+1)]));
    th.dataset.columnId=stringValue(col.id);
    th.append(command(['在第 '+(i+1)+' 列后插入','Insert after column '+(i+1)],'plus','insertColumn',numeric(col.id),numeric(col.width)<2));
    head.append(th);
  });
  const body=table.createTBody();
  rows.forEach((row,i)=>{
    const tr=body.insertRow();
    tr.dataset.rowId=stringValue(row.id);
    const actions=tr.insertCell();
    actions.style.whiteSpace='nowrap';
    actions.append(command(['第 '+(i+1)+' 行上移','Move row '+(i+1)+' up'],'arrow-up','moveRowUp',numeric(row.id),i===0),
      command(['第 '+(i+1)+' 行下移','Move row '+(i+1)+' down'],'arrow-down','moveRowDown',numeric(row.id),i===rows.length-1),
      command(['复制第 '+(i+1)+' 行','Duplicate row '+(i+1)],'copy','copyRow',numeric(row.id),numeric(row.height)<2));
    for (const text of isList(row.cells)?row.cells:[]) {
      const td=tr.insertCell();
      td.textContent=stringValue(text);
      Object.assign(td.style,{padding:'6px 10px',whiteSpace:'pre-wrap',border:'1px solid var(--border)'});
    }
  });
  panel.append(table);
  show();
}

function chartPanel(tools:WordTools,anchor:HTMLElement,label:string){
  const panel=element('section','menu');
  panel.setAttribute('role','dialog');
  panel.setAttribute('aria-label',label);
  Object.assign(panel.style,{padding:'12px',maxWidth:'94vw',maxHeight:'66vh',overflow:'auto'});
  const header=element('div');
  Object.assign(header.style,{display:'flex',alignItems:'center',justifyContent:'space-between',gap:'12px'});
  const close=button(tools.label(['关闭','Close']),()=>tools.app.popups.close(),'x');
  header.append(element('strong','',label),close);
  panel.append(header);
  return {panel,show:()=>{
    tools.app.popups.open(anchor.getBoundingClientRect(),panel);
    close.focus();
  }};
}
