
import {button,element,input,field} from './dom.js';
import {sheetRange,sheetColumn,sheetAddress,sheetLimits} from '@mokrew/document/sheet-layout';
import type {Workbench} from './web.js';
import type {RangePicker} from './sheet-page-setup.js';
import {gridPickButton} from './sheet-tool-controls.js';
import {numeric,object,records,stringValue,type Fields} from './office-ribbon.js';
import {renderOfficeChart} from './office-chart.js';

export function sheetChartOptions(app:Workbench,anchor:HTMLElement,mode:'data'|'styles'|'layout'|'format',
  drawing:Fields,reference:string,rows:boolean,canReshape:boolean,pick:RangePicker,
  send:(changes:Fields[])=>Promise<unknown>){
  const zh=app.language.startsWith('zh');
  const label=(a:string,b:string)=>zh?a:b;
  const chart=object(drawing.chart);
  const plots=records(chart.plots);
  const series=plots.flatMap(plot=>records(plot.series));
  const first=series[0]!;
  const scope=series.find(s=>s.index===drawing.seriesIndex)??first;
  const panel=element('div','menu form-popover sheet-chart-options');
  panel.setAttribute('role','dialog');
  const title=mode==='data'?label('选择数据','Select data'):mode==='styles'?label('快速样式','Quick styles'):
    mode==='layout'?label('图表元素设置','Chart elements'):stringValue(drawing.partName)||label('设置系列格式','Format series');
  panel.setAttribute('aria-label',title);
  const controls=element('div','sheet-chart-fields');
  const sample=element('div','sheet-chart-sample');
  const ok=button(label('确定','OK'),()=>{
    if(ok.disabled)return;
    app.act(async()=>{
      ok.disabled=true;
      try{if(changes.length)await send(changes);if(panel.isConnected)app.popups.close()}
      finally{ok.disabled=false}
    });
  },undefined,'primary-button');
  const cancel=button(label('取消','Cancel'),()=>app.popups.close(),undefined,'flat-button');
  const footer=element('div','actions');
  footer.append(cancel,ok);
  panel.append(element('strong','',title),controls,sample,footer);
  let changes:Fields[]=[];
  const mapSeries=(apply:(item:Fields,index:number)=>Fields)=>({...chart,plots:plots.map(plot=>({...plot,series:records(plot.series).map(apply)}))});
  const render=(current:Fields)=>sample.replaceChildren(renderOfficeChart(current));
  const check=(name:string,checked:boolean,parent:HTMLElement=controls)=>{
    const item=input(name,'','checkbox');
    item.checked=checked;
    parent.append(field(name,item));
    return item;
  };
  render(chart);
  if(mode==='data'){
    const ref=input(label('图表数据区域','Chart data range'),reference);
    const source=element('div','actions');
    source.append(ref,gridPickButton(app,panel,ref,pick));
    controls.append(source);
    const header=check(label('所选区域包含首行标题','Selection includes headers'),false);
    const byRow=check(label('按行绘制系列','Series in rows'),rows);
    ref.disabled=header.disabled=byRow.disabled=!canReshape;
    source.querySelector('button')!.disabled=!canReshape;
    const lists=element('div','sheet-chart-lists');
    const x=element('fieldset'),y=element('fieldset');
    x.append(element('legend','',label('图例项（系列）','Series')));
    y.append(element('legend','',label('分类轴标签','Categories')));
    lists.append(x,y);
    controls.append(lists);
    const seriesFields=series.map((s,i)=>check(stringValue(s.name)||String(i+1),!s.hidden,x));
    const hidden=Array.isArray(chart.hiddenCategories)?chart.hiddenCategories:[];
    const indices:number[]=Array.isArray(first.availableIndices)?first.availableIndices:[];
    const categories=Array.isArray(first.rawCategories)?first.rawCategories:[];
    const categoryFields=indices.map(i=>check(String(categories[i]??i+1),!hidden.includes(i),y));
    const refresh=()=>{
      const replace=reference!==ref.value||byRow.checked!==rows||header.checked;
      x.disabled=y.disabled=replace;
      if(replace){
        const area=sheetRange(ref.value.trim().replace(/^=/u,''));
        ok.disabled=!area||area.start.column===area.end.column;
        changes=[{kind:'setChartSource',source:ref.value,rows:byRow.checked,includesHeader:header.checked}];
        sample.replaceChildren(element('span','',label('按新区域重新生成系列和分类，清除图表筛选。','Rebuild series and categories and clear chart filters.')));
        return;
      }
      const removed=series.filter((s,i)=>!seriesFields[i]?.checked).map(s=>s.index);
      const mask=[...hidden.filter(n=>!indices.includes(n)),...indices.filter((n,i)=>!categoryFields[i]?.checked)];
      ok.disabled=removed.length===series.length||indices.length>0&&indices.every(n=>mask.includes(n));
      changes=[{kind:'setChartSelection',series:removed,categories:mask}];
      render(mapSeries(item=>{
        const at=indices.filter(i=>!mask.includes(i));
        const values=item.rawValues;
        return {...item,hidden:removed.includes(item.index),sourceIndices:at,categories:at.map(i=>categories[i]),
          values:Array.isArray(values)?at.map(i=>values[i]):item.values};
      }));
    };
    controls.oninput=refresh;
    controls.onchange=refresh;
  }else if(mode==='styles'){
    const sets=[['#4279b5','#d27645','#408370','#8a63a1'],['#166748','#4da474','#9ed5a0','#e2b64e'],
      ['#374d79','#739ad0','#eb8776','#f1c976'],['#583874','#ab7ab0','#eba970','#77b3a8']];
    sets.forEach((colors,i)=>{
      const swatch=button(i===0?label('重置系列颜色','Reset series colors'):label('配色 ','Palette ')+i,()=>{
        const color=(item:Fields)=>colors[series.indexOf(item)%colors.length]!;
        changes=series.map(item=>({kind:'setChartAppearance',seriesIndex:item.index,color:color(item)}));
        render(mapSeries(item=>({...item,fillColor:color(item)})));
      },undefined,'sheet-chart-swatch');
      swatch.replaceChildren(...colors.map(color=>{const bar=element('i');bar.style.background=color;return bar}));
      controls.append(swatch);
    });
  }else if(mode==='layout'){
    const heading=input(label('图表标题','Chart title'),stringValue(chart.title));
    const legend=element('select');
    for(const [v,name] of [['none',label('隐藏','Hide')],['b',label('底部','Bottom')],['r',label('右侧','Right')],
      ['t',label('上方','Top')],['l',label('左侧','Left')]] as const)legend.add(new Option(name,v));
    const oldPosition=chart.legend?stringValue(object(chart.legend).position)[0]||'b':'none';
    legend.value=oldPosition;
    const presets=element('div','actions');
    controls.append(presets,field(heading.placeholder,heading),field(label('图例位置','Legend position'),legend));
    const labels=check(label('显示数值标签','Show values'),object(first.dataLabels).showValue===true);
    labels.disabled=!plots.every(p=>['bar','line','area'].includes(stringValue(p.type))&&p.direction!=='bar');
    let changeLabels=false;
    const refresh=()=>{
      changes=[];
      if(heading.value!==stringValue(chart.title))changes.push({kind:'setChartTitle',title:heading.value});
      if(legend.value!==oldPosition)changes.push({kind:'setChartLegend',position:legend.value});
      if(!labels.disabled&&changeLabels)changes.push(...series.map(s=>({kind:'setChartDataLabels',seriesIndex:s.index,position:'ctr',
        showValue:labels.checked,showCategory:object(s.dataLabels).showCategory===true})));
      const side=({b:'bottom',r:'right',t:'top',l:'left'} as Record<string,string>)[legend.value];
      render({...mapSeries(s=>!changeLabels?s:{...s,dataLabels:{...object(s.dataLabels),showValue:labels.checked,position:'ctr'}}),
        title:heading.value,seriesLegend:!!side,legend:side?{position:side}:undefined});
    };
    for(const [name,side,values] of [[label('标题与图例','Title and legend'),'b',false],
      [label('右侧图例','Right legend'),'r',true],[label('仅标签','Labels only'),'none',true]] as const) {
      const preset=button(name,()=>{
        heading.value=side==='none'?'':stringValue(chart.title)||stringValue(drawing.name);
        legend.value=side;
        if(!labels.disabled){labels.checked=values;changeLabels=true}
        refresh();
      });
      preset.disabled=side==='none'&&labels.disabled;
      presets.append(preset);
    }
    labels.oninput=()=>{changeLabels=true};
    controls.oninput=refresh;
  }else{
    const point=typeof drawing.pointIndex==='number'?drawing.pointIndex:undefined;
    const previous=point===undefined?scope:object(object(scope.pointColors)[String(point)]);
    const fill=input(label('填充颜色','Fill color'),stringValue(previous.fillColor)||stringValue(scope.fillColor)||'#4279b5','color');
    const line=input(label('线条颜色','Line color'),stringValue(previous.lineColor)||stringValue(scope.lineColor)||'#273443','color');
    const originalFill=fill.value,originalLine=line.value;
    controls.append(field(fill.placeholder,fill),field(line.placeholder,line));
    const shadow=check(label('效果 · 外部阴影','Effects · Outer shadow'),previous.shadow===true);
    const refresh=()=>{
      const style:Fields={};
      const action={kind:'setChartAppearance',seriesIndex:numeric(scope.index),pointIndex:point};
      changes=[];
      if(fill.value!==originalFill){style.fillColor=fill.value;changes.push({...action,color:fill.value})}
      if(line.value!==originalLine){style.lineColor=line.value;changes.push({...action,color:line.value,line:true})}
      if(shadow.checked!==(previous.shadow===true)){style.shadow=shadow.checked;changes.push({...action,shadow:shadow.checked})}
      render(mapSeries(s=>s.index!==scope.index?s:point===undefined?{...s,...style}:
        {...s,pointColors:{...object(s.pointColors),[point]:{...previous,...style}}}));
    };
    controls.oninput=refresh;
  }
  app.popups.open(anchor,panel);
}


export function openQuickChart(app:Workbench,anchor:HTMLElement,selection:{sheet:string;range:string},sheetName:string,
  initial:string,types:[string,string][],read:(query:Fields)=>Promise<Fields>,send:(settings:Fields)=>Promise<unknown>){
  const area=sheetRange(selection.range);
  if(!area)return;
  const {start,end}=area;
  const text=(cn:string,en:string)=>app.language.startsWith('zh')?cn:en;
  const panel=element('div','menu form-popover sheet-chart-options');
  panel.setAttribute('role','dialog');
  panel.setAttribute('aria-label',text('快速插入图表','Quick chart'));
  const type=element('select');
  type.setAttribute('aria-label',text('图表类型','Chart type'));
  types.forEach(([id,label])=>type.add(new Option(label,id)));
  type.value=initial;
  const header=input(text('首行是标题','First row is header'),'','checkbox');
  const labelColumn=input(text('首列为分类','First column contains categories'),'','checkbox');
  labelColumn.checked=start.column<end.column;
  labelColumn.disabled=start.column===end.column;
  const target=input(text('图表位置','Chart location'),sheetColumn(Math.min(sheetLimits.columns,end.column+2))+start.row);
  const title=input(text('标题','Title'));
  const summary=element('div','sheet-new-series');
  const sample=element('div','sheet-chart-sample');
  const status=element('small','muted');
  const actions=element('div','actions');
  const ok=button(text('插入','Insert'),()=>{
    if(ok.disabled||!draft)return;
    app.act(async()=>{
      ok.disabled=true;
      try{await send(draft!);if(panel.isConnected)app.popups.close()}
      finally{ok.disabled=false}
    });
  },undefined,'primary-button');
  ok.disabled=true;
  const fields=element('div','sheet-chart-fields');
  fields.append(field(type.getAttribute('aria-label')!,type),field(header.placeholder,header),field(labelColumn.placeholder,labelColumn),
    field(title.placeholder,title),field(target.placeholder,target),summary,sample,status);
  actions.append(button(text('取消','Cancel'),()=>app.popups.close()),ok);
  panel.append(fields,actions);
  app.popups.open(anchor,panel);
  const cells=new Map<string,Fields>();
  const prefix="'"+sheetName.replaceAll("'","''")+"'!";
  const lastRow=Math.min(end.row,start.row+32);
  let draft:Fields|undefined;
  const at=(r:number,c:number)=>cells.get(sheetColumn(c)+r);
  function update(){
    const from=start.row+Number(header.checked);
    const col=start.column+Number(labelColumn.checked);
    const range=(c:number)=>prefix+sheetColumn(c)+from+':'+sheetColumn(c)+end.row;
    const stop=type.value==='pie'?col:end.column;
    const categories=Array.from({length:lastRow-from+1},(_,i)=>labelColumn.checked?at(from+i,start.column)?.value:i+1);
    const series=Array.from({length:stop-col+1},(_,i)=>{
      const c=col+i;
      const top=header.checked?String(at(start.row,c)?.value??'').trim():'';
      return {name:top||sheetColumn(c),valuesFormula:range(c),categories,index:i,
        values:categories.map((_,j)=>{const cell=at(j+from,c);return cell?.rawValue??cell?.value??null})};
    });
    const kind=type.value==='horizontalBar'?'bar':type.value;
    const categoriesFormula=labelColumn.checked?range(start.column):undefined;
    summary.textContent=text('分类 ','Categories ')+(categoriesFormula??text('自动编号','Automatic'))+'\n'+
      series.map(s=>s.name+'　'+s.valuesFormula).join('\n');
    sample.replaceChildren(renderOfficeChart({title:title.value,legend:{position:'bottom'},seriesLegend:series.length>1,
      plots:[{type:kind,direction:type.value==='horizontalBar'?'bar':'col',series}]}));
    const point=sheetAddress(target.value.trim().toUpperCase());
    const invalid=!point;
    status.textContent=invalid?text('请输入本表中的单元格地址。','Enter a cell on this sheet.'):
      lastRow<end.row?text('预览显示前 32 行，插入时使用完整选区。','Preview shows 32 rows. Insert uses the whole selection.'):'';
    ok.disabled=invalid;
    const specs=series.map(({name,valuesFormula})=>({name,valuesFormula}));
    draft=!point?undefined:{name:title.value||type.selectedOptions[0]?.text,title:title.value,chartType:type.value,
      categoriesFormula,valuesFormula:specs[0]!.valuesFormula,seriesName:specs[0]!.name,extraSeries:specs.slice(1),
      legend:specs.length>1,anchor:{kind:'oneCell',from:{row:point.row,column:point.column,rowOffset:0,columnOffset:0},width:360,height:220}};
  }
  void read({sheet:selection.sheet,rowStart:start.row,columnStart:start.column,rowCount:lastRow-start.row+1,
    columnCount:end.column-start.column+1}).then(data=>{
    if(!panel.isConnected)return;
    for(const row of records(data.rows))for(const cell of records(row.cells))cells.set(String(cell.ref),cell);
    const testColumn=start.column+Number(labelColumn.checked);
    const numeric=(row:number)=>['number','date'].includes(stringValue(at(row,testColumn)?.textKind));
    header.checked=!numeric(start.row)&&numeric(start.row+1);
    fields.oninput=update;
    update();
  }).catch(error=>{status.textContent=String(error)});
}
