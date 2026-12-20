import { button, element } from './dom.js';
import { numeric, object, records, stringValue, type Caption, type Fields, type OfficeTools } from './office-ribbon.js';

export function chartTableActions(tools:OfficeTools,drawing:Fields,anchor:HTMLElement) {
  const members=records(object(object(drawing.chart).userShapes).members);
  return members.filter(m=>m.table && members.filter(other=>other.id===m.id).length===1).map(member=>{
    const name=stringValue(member.name)||stringValue(member.id);
    const label=tools.label(['图表附表 '+name,'Chart table '+name]);
    return {label,icon:'table',run:()=>openTable(tools,drawing,member,anchor,label)};
  });
}

function openTable(tools:OfficeTools,drawing:Fields,member:Fields,anchor:HTMLElement,label:string) {
  const source=object(member.table);
  const columns=records(source.columns),rows=records(source.rows);
  const panel=element('section','menu');
  panel.setAttribute('role','dialog');
  panel.setAttribute('aria-label',label);
  Object.assign(panel.style,{padding:'12px',maxWidth:'94vw',maxHeight:'66vh',overflow:'auto'});
  const header=element('div');
  Object.assign(header.style,{display:'flex',alignItems:'center',justifyContent:'space-between',gap:'12px'});
  const close=button(tools.label(['关闭','Close']),()=>tools.app.popups.close(),'x');
  header.append(element('strong','',label),close);
  const table=element('table');
  table.style.borderCollapse='collapse';
  const command=(label:Caption,glyph:string,operation:string,targetId:unknown,disabled:boolean)=>{
    const control=button(tools.label(label),()=>{
      tools.app.popups.close();
      tools.app.act(()=>tools.dispatch({kind:'word.updateChart',drawingId:drawing.drawingId,
        userShape:{id:member.id,expectedName:member.name,table:{operation,targetId}}}));
    },glyph);
    control.disabled=disabled;
    return control;
  };
  const head=table.createTHead().insertRow();
  head.append(element('th','',tools.label(['行操作','Rows'])));
  columns.forEach((col,i)=>{
    const th=element('th','',tools.label(['第 '+(i+1)+' 列','Column '+(i+1)]));
    th.dataset.columnId=stringValue(col.id);
    th.append(command(['在第 '+(i+1)+' 列后插入','Insert after column '+(i+1)],'plus','insertColumn',col.id,numeric(col.width)<2));
    head.append(th);
  });
  const body=table.createTBody();
  rows.forEach((row,i)=>{
    const tr=body.insertRow();
    tr.dataset.rowId=stringValue(row.id);
    const actions=tr.insertCell();
    actions.style.whiteSpace='nowrap';
    actions.append(command(['第 '+(i+1)+' 行上移','Move row '+(i+1)+' up'],'arrow-up','moveRowUp',row.id,i===0),
      command(['第 '+(i+1)+' 行下移','Move row '+(i+1)+' down'],'arrow-down','moveRowDown',row.id,i===rows.length-1),
      command(['复制第 '+(i+1)+' 行','Duplicate row '+(i+1)],'copy','copyRow',row.id,numeric(row.height)<2));
    for (const text of Array.isArray(row.cells)?row.cells:[]) {
      const td=tr.insertCell();
      td.textContent=stringValue(text);
      Object.assign(td.style,{padding:'6px 10px',whiteSpace:'pre-wrap',border:'1px solid var(--border)'});
    }
  });
  panel.append(header,table);
  tools.app.popups.open(anchor.getBoundingClientRect(),panel);
  close.focus();
}
