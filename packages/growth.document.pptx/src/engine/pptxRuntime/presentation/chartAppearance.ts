// @ts-nocheck
import { cloneOoxmlNode, ooxmlElement, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { allDescendants, attribute, elementChildren, elementText, firstChild, insertBeforeNamedChildren, removeNode, setElementText } from './editorXmlSupport.js';

import { pptxSeriesCategories } from './chartTypes.js';

export const pptxChartAppearanceCommands = ['setChartLayout', 'setChartStyle', 'setChartAxisTitle', 'setChartLegend', 'setChartDataLabels',
  'setChartPointLabel','setChartMarker','setChartLogScale','setChartMinorGridlines','setChartDataTable'].map(command => 'presentation.' + command);
export const isPptxChartAppearanceEdit = kind => pptxChartAppearanceCommands.includes(kind);
const CHART_ORDER = ['autoTitleDeleted','pivotFmts','view3D','floor','sideWall','backWall','plotArea','legend','plotVisOnly','dispBlanksAs','showDLblsOverMax','extLst'];
const LABEL_ORDER = ['dLbl','delete','numFmt','spPr','txPr','dLblPos','showLegendKey','showVal','showCatName','showSerName','showPercent',
  'showBubbleSize','separator','showLeaderLines','leaderLines','extLst'];
const AXIS_TITLE_BEFORE = ['numFmt','majorTickMark','minorTickMark','tickLblPos','spPr','txPr','crossAx','extLst'];
const FLAG_XML = { showValue:'showVal',showCategory:'showCatName',showSeries:'showSerName',showLegend:'showLegendKey',
  showPercent:'showPercent',showBubble:'showBubbleSize' };
const MARKER_SYMBOLS = ['circle','dash','diamond','dot','none','picture','plus','square','star','triangle','x'];
const DATA_TABLE_FLAGS = { horizontal:'showHorzBorder', vertical:'showVertBorder', outline:'showOutline', keys:'showKeys' };
const LEGEND_POSITIONS = ['b','t','l','r','tr'];
const props = (local, value) => ({ name: ooxmlName('',local,''), value: String(value) });
const valueOf = (node, child) => attribute(firstChild(node, child), 'val');
const boolean = value => value == null ? undefined : value === '1' || value === 'true';
const number = value => value != null && Number.isFinite(Number(value)) ? Number(value) : undefined;
const compact = object => Object.fromEntries(Object.entries(object).filter(([,value]) => value !== undefined));
const plots = plotArea => elementChildren(plotArea).filter(({ name }) => /Chart$/u.test(name.localName));

function supportedPlot(area) {
  const match = plots(area);
  if (match.length !== 1) return undefined;
  const [plot] = match;
  return plot.name.localName === 'lineChart' || (plot.name.localName === 'barChart' && valueOf(plot,'barDir') === 'col') ? plot : undefined;
}

function chartAxes(area, plot) {
  if (!plot) return {};
  const ids = new Set(elementChildren(plot,'axId').map(child => attribute(child,'val')));
  const nodes = elementChildren(area).filter(node => ids.has(valueOf(node,'axId')));
  return {
    category: nodes.find(node => ['catAx','dateAx'].includes(node.name.localName)),
    value: nodes.find(node => node.name.localName === 'valAx'),
  };
}

function readTitle(node) {
  const source = firstChild(node,'tx');
  const paragraphs = elementChildren(firstChild(source,'rich'),'p');
  if (paragraphs.length) return paragraphs.map(paragraph => allDescendants(paragraph)
    .filter(item => item.name.localName === 't').map(elementText).join('')).join('\n');
  return allDescendants(source).filter(item => item.name.localName === 'v').map(elementText).join(' ');
}

function readLabels(node) {
  if (!node) return undefined;
  const value = Object.fromEntries(Object.entries(FLAG_XML).map(([field,local]) => [field,boolean(valueOf(node,local))]));
  const separator = firstChild(node,'separator');
  return compact({ ...value, hidden: boolean(valueOf(node,'delete')), position: valueOf(node,'dLblPos'),
    separator: separator && elementText(separator) });
}

function pointCache(series) {
  const values = firstChild(series,'val');
  const source = firstChild(values,'numRef') ?? firstChild(values,'numLit');
  return firstChild(source,'numCache') ?? source;
}

function supportsLogScale(axis, plot) {
  if (!axis) return false;
  const scaling = firstChild(axis,'scaling');
  const min = valueOf(scaling,'min'), max = valueOf(scaling,'max');
  const points = elementChildren(plot,'ser').map(series => elementChildren(pointCache(series),'pt'));
  const positive = value => String(value).trim() !== '' && Number.isFinite(Number(value)) && Number(value) > 0;
  return points.length > 0 && [min,max].every(value => value === undefined || positive(value))
    && (min === undefined || max === undefined || Number(min) < Number(max))
    && points.every(series => series.length > 0 && series.every(point => positive(elementText(firstChild(point,'v')))));
}

export function readPptxChartAppearance(root, area) {
  const plot = supportedPlot(area), chart = firstChild(root,'chart');
  if (!plot || !chart) return undefined;
  const manual = firstChild(firstChild(area,'layout'),'manualLayout'), axes = chartAxes(area,plot);
  const layout = manual && compact({
    target: valueOf(manual,'layoutTarget'), xMode:valueOf(manual,'xMode'), yMode:valueOf(manual,'yMode'),
    wMode:valueOf(manual,'wMode'), hMode:valueOf(manual,'hMode'), x:number(valueOf(manual,'x')),
    y:number(valueOf(manual,'y')), width:number(valueOf(manual,'w')), height:number(valueOf(manual,'h')),
  });
  const legend = firstChild(chart,'legend');
  const series = elementChildren(plot,'ser').map((element,index) => {
    const labels = firstChild(element,'dLbls');
    const marker = firstChild(element,'marker');
    return compact({
      index: number(valueOf(element,'idx')) ?? index,
      indices: elementChildren(pointCache(element),'pt').map(node => number(attribute(node,'idx')))
        .filter(value => Number.isSafeInteger(value) && value >= 0).sort((a,b) => a-b),
      labels: readLabels(labels),
      marker: marker && compact({ symbol:valueOf(marker,'symbol'), size:number(valueOf(marker,'size')) }),
      points: elementChildren(labels,'dLbl').map(point => compact({
        index:number(valueOf(point,'idx')), ...readLabels(point), text:firstChild(point,'tx') && readTitle(point),
      })),
    });
  });
  const scaling = firstChild(axes.value,'scaling');
  const gridlines = firstChild(axes.value,'minorGridlines');
  const line = firstChild(firstChild(gridlines,'spPr'),'ln');
  const lineColor = attribute(firstChild(firstChild(line,'solidFill'),'srgbClr'),'val');
  const table = firstChild(area,'dTable');
  return Object.freeze(compact({
    plot:plot.name.localName === 'barChart' ? 'column' : 'line',
    layout, style:number(valueOf(root,'style')), canAddSeries:Boolean(pptxSeriesCategories(plot)),
    canSetStyle: !elementChildren(root).some(child => child.name.localName === 'AlternateContent'
      && allDescendants(child).some(item => item.name.localName === 'style')),
    axisTitles: compact({ category: axes.category && readTitle(firstChild(axes.category,'title')),
      value: axes.value && readTitle(firstChild(axes.value,'title')) }),
    scale: axes.value && compact({ min:number(valueOf(scaling,'min')), max:number(valueOf(scaling,'max')),
      step:number(valueOf(axes.value,'majorUnit')), logBase:number(valueOf(scaling,'logBase')), minorStep:number(valueOf(axes.value,'minorUnit')) }),
    logScaleAllowed:supportsLogScale(axes.value,plot),
    minorGridlines:gridlines && compact({ color:lineColor, dash:valueOf(line,'prstDash'), hidden:Boolean(firstChild(line,'noFill')) }),
    dataTable:table && Object.fromEntries(Object.entries(DATA_TABLE_FLAGS).map(([field,local]) =>
      [field,Boolean(firstChild(table,local) && (boolean(valueOf(table,local)) ?? true))])),
    legend: legend && { position:valueOf(legend,'legendPos') ?? 'r', overlay:Boolean(boolean(valueOf(legend,'overlay'))) },
    labels:readLabels(firstChild(plot,'dLbls')), series,
  }));
}

export function updatePptxChartAppearance(chartSpace, area, drawingNamespace, command) {
  const plot = supportedPlot(area), chart = firstChild(chartSpace,'chart');
  if (!plot || !chart) throw new Error('PPTX appearance editing requires a single column or line plot');
  const chartName = local => ooxmlName(chart.name.prefix,local,chart.name.namespaceUri);
  const node = (local, children = []) => ooxmlElement(chartName(local),[],children);
  const val = (local, value) => ooxmlElement(chartName(local),[props('val',value)]);
  const attr = (element, name, value) => setOoxmlAttribute(element,ooxmlName('',name,''),String(value));
  const ensure = (owner, name, before) => {
    const current = firstChild(owner,name);
    if (current) return current;
    const created = node(name);
    insertBeforeNamedChildren(owner,created,before);
    return created;
  };
  const upsert = (owner, name, value, order) => {
    const element = firstChild(owner,name);
    if (element) attr(element,'val',value);
    else insertBeforeNamedChildren(owner,val(name,value),order.slice(order.indexOf(name)+1));
  };
  const rich = text => {
    const a = (local, children = []) => ooxmlElement(ooxmlName('a',local,drawingNamespace),[],children);
    const body = a('p',[a('r',[a('t',[{ kind:'text',value:text }])])]);
    const item = node('rich',[a('bodyPr'),a('lstStyle'),body]);
    setOoxmlAttribute(item,ooxmlName('xmlns','a','http://www.w3.org/2000/xmlns/'),drawingNamespace);
    return node('tx',[item]);
  };
  const validateText = text => {
    if (typeof text !== 'string' || text.length > 512 || /[\u0000-\u0008\u000b\u000c\u000e-\u001f]/u.test(text)) {
      throw new TypeError('PPTX chart text must contain at most 512 valid characters');
    }
    return text;
  };
  const setRichText = (owner, text) => {
    const prior = firstChild(owner,'tx');
    if (!prior) {
      insertBeforeNamedChildren(owner,rich(text),owner.name.localName === 'dLbl' ? LABEL_ORDER.slice(2)
        : ['layout','overlay','spPr','txPr','extLst']);
      return;
    }
    const runs = allDescendants(firstChild(prior,'rich')).filter(item => item.name.localName === 't');
    if (runs.length !== 1) throw new Error('PPTX chart title or label has complex or linked text');
    setElementText(runs[0],text);
  };
  switch (command.kind) {
    case 'presentation.setChartLayout': {
      const existing = firstChild(area,'layout');
      const manual = firstChild(existing,'manualLayout');
      if (command.mode === 'automatic') {
        if (manual) {
          removeNode(existing,manual);
          if (!elementChildren(existing).length) removeNode(area,existing);
        }
      } else if (command.mode === 'compact') {
        const layout = ensure(area,'layout',elementChildren(area).map(item => item.name.localName));
        const target = ensure(layout,'manualLayout',['extLst']);
        const values = {layoutTarget:'inner',xMode:'edge',yMode:'edge',wMode:'factor',hMode:'factor',x:'0.20',y:'0.25',w:'0.65',h:'0.48'};
        for (const [name,value] of Object.entries(values)) upsert(target,name,value,[...Object.keys(values),'extLst']);
      } else throw new TypeError('Choose automatic or compact PPTX chart layout');
      break;
    }
    case 'presentation.setChartStyle': {
      if (![10,26].includes(command.style)) throw new TypeError('PPTX chart style must be preset 10 or 26');
      if (!readPptxChartAppearance(chartSpace,area).canSetStyle) throw new Error('PPTX chart uses an alternate style definition');
      upsert(chartSpace,'style',command.style,['style','clrMapOvr','pivotSource','protection','chart','spPr','txPr','externalData','printSettings','userShapes','extLst']);
      break;
    }
    case 'presentation.setChartAxisTitle': {
      const axis = chartAxes(area,plot)[command.axis];
      if (!axis || !['category','value'].includes(command.axis)) throw new Error('PPTX chart axis was not found');
      const text = validateText(command.text);
      if (text === readTitle(firstChild(axis,'title'))) break;
      if (!text.trim()) {
        const existing = firstChild(axis,'title');
        if (existing) removeNode(axis,existing);
        break;
      }
      const title = ensure(axis,'title',AXIS_TITLE_BEFORE);
      setRichText(title,text);
      break;
    }
    case 'presentation.setChartLegend': {
      const existing = firstChild(chart,'legend');
      if (command.position === null) {
        if (existing) removeNode(chart,existing);
        break;
      }
      if (!LEGEND_POSITIONS.includes(command.position)) throw new TypeError('Invalid PPTX chart legend position');
      const legend = ensure(chart,'legend',CHART_ORDER.slice(CHART_ORDER.indexOf('legend')+1));
      upsert(legend,'legendPos',command.position,['legendPos','legendEntry','layout','overlay','spPr','txPr','extLst']);
      if (!existing) upsert(legend,'overlay','0',['overlay','spPr','txPr','extLst']);
      break;
    }
    case 'presentation.setChartDataLabels': {
      const positions = plot.name.localName === 'barChart' ? ['ctr','inEnd','inBase','outEnd'] : ['ctr','t','b','l','r'];
      if (!positions.includes(command.position) || ![command.showValue,command.showSeries,command.showCategory].every(x => typeof x === 'boolean')
        || typeof command.separator !== 'string' || command.separator.length > 32) throw new TypeError('Invalid PPTX data label settings');
      validateText(command.separator);
      const labels = ensure(plot,'dLbls',['gapWidth','overlap','dropLines','hiLowLines','upDownBars','marker','smooth','axId','extLst']);
      if (boolean(valueOf(labels,'delete'))) upsert(labels,'delete','0',LABEL_ORDER);
      upsert(labels,'dLblPos',command.position,LABEL_ORDER);
      for (const field of ['showValue','showSeries','showCategory']) upsert(labels,FLAG_XML[field],command[field] ? '1' : '0',LABEL_ORDER);
      const separator = ensure(labels,'separator',LABEL_ORDER.slice(LABEL_ORDER.indexOf('separator')+1));
      setElementText(separator,command.separator);
      break;
    }
    case 'presentation.setChartMarker': {
      if (plot.name.localName !== 'lineChart') throw new Error('PPTX marker editing requires a line series');
      const series = elementChildren(plot,'ser').find(item => number(valueOf(item,'idx')) === command.seriesIndex);
      if (!series) throw new Error('PPTX chart series was not found');
      if (!MARKER_SYMBOLS.includes(command.symbol) || command.symbol === 'picture'
        || !Number.isInteger(command.size) || command.size < 2 || command.size > 72) throw new TypeError('Invalid PPTX series marker');
      const marker = ensure(series,'marker',['dPt','dLbls','trendline','errBars','cat','val','smooth','extLst']);
      upsert(marker,'symbol',command.symbol,['symbol','size','spPr','extLst']);
      upsert(marker,'size',command.size,['symbol','size','spPr','extLst']);
      break;
    }
    case 'presentation.setChartLogScale': {
      const axis = chartAxes(area,plot).value;
      if (!axis) throw new Error('PPTX value axis was not found');
      const scaling = firstChild(axis,'scaling');
      if (!scaling) throw new Error('PPTX value axis scaling was not found');
      const current = firstChild(scaling,'logBase');
      if (command.base === null) {
        if (current) removeNode(scaling,current);
        break;
      }
      if (!Number.isFinite(command.base) || command.base < 2 || command.base > 1000) throw new TypeError('Invalid PPTX logarithmic base');
      if (!supportsLogScale(axis,plot)) throw new Error('PPTX logarithmic scale requires positive values and bounds');
      upsert(scaling,'logBase',command.base,['logBase','orientation','max','min','extLst']);
      break;
    }
    case 'presentation.setChartMinorGridlines': {
      const axis = chartAxes(area,plot).value;
      if (!axis) throw new Error('PPTX value axis was not found');
      if (typeof command.visible !== 'boolean') throw new TypeError('Choose whether to show PPTX minor gridlines');
      const current = firstChild(axis,'minorGridlines');
      if (!command.visible) {
        if (current) removeNode(axis,current);
      } else if (!current) {
        const a = (local, children = [], attrs = []) => ooxmlElement(ooxmlName('a',local,drawingNamespace),attrs,children);
        const line = a('ln',[a('solidFill',[a('srgbClr',[],[props('val','839B9F')])]),
          a('prstDash',[],[props('val','sysDot')])],[props('w','7620')]);
        const style = node('spPr',[line]);
        setOoxmlAttribute(style,ooxmlName('xmlns','a','http://www.w3.org/2000/xmlns/'),drawingNamespace);
        insertBeforeNamedChildren(axis,node('minorGridlines',[style]),['title','numFmt','majorTickMark','minorTickMark','tickLblPos',
          'spPr','txPr','crossAx','crosses','crossesAt','crossBetween','majorUnit','minorUnit','dispUnits','extLst']);
      }
      break;
    }
    case 'presentation.setChartDataTable': {
      if (typeof command.visible !== 'boolean') throw new TypeError('Choose whether to show a PPTX chart data table');
      const current = firstChild(area,'dTable');
      if (!command.visible) {
        if (current) removeNode(area,current);
        break;
      }
      const entries = Object.entries(DATA_TABLE_FLAGS);
      if (entries.some(([field]) => command[field] !== undefined && typeof command[field] !== 'boolean')) {
        throw new TypeError('Invalid PPTX chart data table flags');
      }
      const table = current ?? ensure(area,'dTable',['spPr','extLst']);
      const order = [...Object.values(DATA_TABLE_FLAGS),'spPr','txPr','extLst'];
      for (const [field,local] of entries) {
        if (!current || command[field] !== undefined) upsert(table,local,command[field] === false ? '0' : '1',order);
      }
      break;
    }
    case 'presentation.setChartPointLabel': {
      const series = elementChildren(plot,'ser').find((item,index) => (number(valueOf(item,'idx')) ?? index) === command.seriesIndex);
      const cache = pointCache(series);
      if (!series || !Number.isInteger(command.pointIndex)
        || !elementChildren(cache,'pt').some(point => number(attribute(point,'idx')) === command.pointIndex)) throw new Error('PPTX chart data point was not found');
      const text = validateText(command.text);
      if (!text.trim()) throw new TypeError('Enter a non-empty PPTX chart point label');
      let labels = firstChild(series,'dLbls');
      if (!labels) {
        const baseline = firstChild(plot,'dLbls');
        labels = baseline ? cloneOoxmlNode(baseline) : node('dLbls');
        insertBeforeNamedChildren(series,labels,['trendline','errBars','cat','val','shape','smooth','extLst']);
      }
      let point = elementChildren(labels,'dLbl').find(item => number(valueOf(item,'idx')) === command.pointIndex);
      if (!point) {
        point = node('dLbl',[val('idx',command.pointIndex),rich(text)]);
        insertBeforeNamedChildren(labels,point,LABEL_ORDER.slice(1));
      } else if (text !== readTitle(point)) setRichText(point,text);
      const order = ['idx','delete','layout','tx',...LABEL_ORDER.slice(2)];
      if (boolean(valueOf(point,'delete'))) upsert(point,'delete','0',order);
      upsert(point,'dLblPos',plot.name.localName === 'barChart' ? 'outEnd' : 't',order);
      for (const local of Object.values(FLAG_XML)) upsert(point,local,'0',order);
      break;
    }
  }
}
