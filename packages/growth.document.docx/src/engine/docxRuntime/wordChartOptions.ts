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
import { optionalField, isList } from '@mokrew/contracts/field-values';
import { OOXML_NAMESPACE as ns } from '@mokrew/document/opc/ooxml/namespaces';
import { getOoxmlAttribute, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import type { NativeElement as Element } from './ast/wordNodes.js';

// Project only editable scalar properties from the native chart. The key
// identifies a field in this projection. It never becomes an XML path for
// the writer to evaluate and cannot address formulas, links or extensions.
type Scalar = string | number | boolean;
type Rule = {
  type: 'decimal' | 'integer' | 'percentage' | 'flag' | 'choice' | 'string' | 'rgb' | 'paper';
  low?: number; high?: number; choices?: string[]; initial?: Scalar;
};
type Binding = { node: Element; attribute: string; rule: Rule; raw?: string; key: string };
type Option = { key: string; value: Scalar; defaulted?: true; unit?: 'percent' };
const rules = new Map<string, Map<string,Rule>>();
const uint = 4294967295;
const choices = (values:string,initial?:string):Rule => ({type:'choice',choices:values.split(' '),...optionalField('initial', initial)});
const count = (low:number,high:number,initial?:number):Rule => ({type:'integer',low,high,...optionalField('initial', initial)});
const percent = (low:number,high:number,initial?:number):Rule => ({type:'percentage',low,high,...optionalField('initial', initial)});
const decimal = (low?:number,high?:number):Rule => ({type:'decimal',...optionalField('low', low),...optionalField('high', high)});
const flag = (initial=true):Rule => ({type:'flag',initial});
function register(parents:string, fields:string, rule:Rule, attribute='val') {
  for (const parent of parents.split(' ')) for (const field of fields.split(' ')) {
    const id = parent + '/' + field;
    const entries = rules.get(id) ?? new Map<string,Rule>();
    entries.set(attribute,rule);
    rules.set(id,entries);
  }
}
const plotNames = 'barChart bar3DChart areaChart area3DChart lineChart line3DChart stockChart radarChart scatterChart bubbleChart pieChart pie3DChart doughnutChart ofPieChart surfaceChart surface3DChart';
const axes = 'catAx dateAx valAx serAx';
const labels = 'dLbl dLbls';
register('chartSpace','style',count(1,48));
register('chartSpace','lang',{type:'string'});
register('chartSpace','roundedCorners',flag());
register('pivotSource','fmtId',count(0,uint));
register('legend title','overlay',flag());
register('externalData','autoUpdate',flag());
register('protection','selection',flag());
register('chart','autoTitleDeleted showDLblsOverMax',flag());
register('legendEntry','delete',flag());
register('manualLayout','layoutTarget',choices('inner outer','outer'));
register('manualLayout','xMode yMode wMode hMode',choices('edge factor','factor'));
register('manualLayout','x y',decimal(-1,1));
register('manualLayout','w h',decimal(0,1));
register('view3D','rotX',count(-90,90,0));
register('view3D','rotY',count(0,360,0));
register('view3D','perspective',count(0,240,30));
register('view3D','hPercent',percent(5,500,100));
register('view3D','depthPercent',percent(20,2000,100));
register('view3D','rAngAx',flag());
register('floor backWall sideWall','thickness',percent(0,Number.MAX_SAFE_INTEGER));
register('dTable','showHorzBorder showVertBorder showOutline showKeys',flag());
register('bubbleChart','bubbleScale',percent(0,300,100));
register('bubbleChart','sizeRepresents',choices('area w','area'));
register('bubbleChart','showNegBubbles',flag());
register('bubbleChart ser dPt','bubble3D',flag());
register('pieChart doughnutChart','firstSliceAng',count(0,360,0));
register('doughnutChart','holeSize',percent(1,90,10));
register('ofPieChart','ofPieType',choices('pie bar','pie'));
register('ofPieChart','splitType',choices('auto cust percent pos val','auto'));
register('ofPieChart','splitPos',decimal());
register('ofPieChart','secondPieSize',percent(5,200,75));
register('custSplit','secondPiePt',count(0,uint));
register(axes+' '+labels+' trendlineLbl','numFmt',{type:'string'},'formatCode');
register(axes+' '+labels+' trendlineLbl','numFmt',{type:'flag'},'sourceLinked');
register(labels,'dLblPos',choices('bestFit b ctr inBase inEnd l outEnd r t'));
register(labels,'showLegendKey showVal showCatName showSerName showPercent showBubbleSize delete',flag());
register('dLbls','showLeaderLines',flag());
register('marker','symbol',choices('circle dash diamond dot none picture plus square star triangle x auto'));
register('marker','size',count(2,72,5));
register('trendline','trendlineType',choices('exp linear log movingAvg poly power','linear'));
register('trendline','order',count(2,6,2));
register('trendline','period',count(2,uint,2));
register('trendline','forward backward intercept',decimal());
register('trendline','dispRSqr dispEq',flag());
register('errBars','errDir',choices('x y'));
register('errBars','errBarType',choices('both minus plus','both'));
register('errBars','errValType',choices('cust fixedVal percentage stdDev stdErr','fixedVal'));
register('errBars','val',decimal());
register('errBars','noEndCap',flag());
register('upDownBars','gapWidth',percent(0,500,150));
register('ser dPt','explosion',count(0,uint));
register('ser dPt','invertIfNegative',flag());
register('lineChart ser','smooth',flag());
register('lineChart','marker',flag());
register('lineChart line3DChart areaChart area3DChart','grouping',choices('percentStacked standard stacked','standard'));
register('barChart bar3DChart','grouping',choices('percentStacked clustered standard stacked','clustered'));
register('barChart bar3DChart','barDir',choices('bar col','col'));
register('bar3DChart ser','shape',choices('cone coneToMax box cylinder pyramid pyramidToMax','box'));
register('scatterChart','scatterStyle',choices('none line lineMarker marker smooth smoothMarker','marker'));
register('radarChart','radarStyle',choices('standard marker filled','standard'));
register(plotNames,'varyColors',flag());
register('surfaceChart surface3DChart','wireframe',flag());
register('area3DChart line3DChart','gapDepth',percent(0,500,150));
register('pictureOptions','applyToFront applyToSides applyToEnd',flag());
register('pictureOptions','pictureFormat',choices('stretch stack stackScale'));
register('pictureOptions','pictureStackUnit',decimal(Number.MIN_VALUE));
register(axes,'axPos',choices('b l r t'));
register(axes,'crosses',choices('autoZero max min'));
register(axes,'crossesAt',decimal());
register('valAx','crossBetween',choices('between midCat'));
register(axes,'majorTickMark minorTickMark',choices('cross in none out','cross'));
register(axes,'tickLblPos',choices('high low nextTo none','nextTo'));
register('catAx','lblAlgn',choices('ctr l r'));
register('catAx serAx','tickLblSkip tickMarkSkip',count(1,uint));
register('dateAx','baseTimeUnit majorTimeUnit minorTimeUnit',choices('days months years','days'));
register('valAx dateAx','majorUnit minorUnit',decimal(Number.MIN_VALUE));
register('dispUnits','builtInUnit',choices('hundreds thousands tenThousands hundredThousands millions tenMillions hundredMillions billions trillions','thousands'));
register('dispUnits','custUnit',decimal(Number.MIN_VALUE));
register('scaling','orientation',choices('maxMin minMax','minMax'));
register('scaling','logBase',decimal(2,1000));
register('scaling','min max',decimal());
for (const name of ['l','r','t','b','header','footer']) register('printSettings','pageMargins',decimal(),name);
for (const name of ['alignWithMargins','differentOddEven','differentFirst']) register('printSettings','headerFooter',flag(name==='alignWithMargins'),name);
for (const name of ['draft','blackAndWhite','useFirstPageNumber']) register('printSettings','pageSetup',flag(false),name);
for (const name of ['horizontalDpi','verticalDpi']) register('printSettings','pageSetup',count(-2147483648,2147483647,600),name);
for (const name of ['firstPageNumber','copies']) register('printSettings','pageSetup',count(0,uint,1),name);
register('printSettings','pageSetup',choices('default portrait landscape','default'),'orientation');
register('printSettings','pageSetup',{type:'paper',initial:1},'paperSize');
register('a:solidFill','a:srgbClr',{type:'rgb'});
register('a:pPr','a:defRPr',{type:'flag'},'b');

const containers = new Map<string,Set<string>>();
function hosts(parents:string, children:string) {
  for (const parent of parents.split(' ')) {
    const entries=containers.get(parent) ?? new Set<string>();
    for (const child of children.split(' ')) entries.add(child);
    containers.set(parent,entries);
  }
}
hosts('chartSpace','chart pivotSource printSettings externalData protection');
hosts('chart','title legend pivotFmts view3D floor sideWall backWall plotArea');
hosts('plotArea',plotNames+' '+axes+' dTable');
hosts('title plotArea legend trendlineLbl dispUnitsLbl dLbl','layout');
hosts('layout','manualLayout');
hosts('legend','legendEntry');
hosts('pivotFmts','pivotFmt');
hosts('pivotFmt','marker dLbl');
hosts('floor sideWall backWall dPt ser','pictureOptions');
hosts(plotNames,'ser dLbls');
hosts('ser','dPt dLbls marker trendline errBars');
hosts('dPt','marker');
hosts('dLbls','dLbl leaderLines');
hosts('trendline','trendlineLbl');
hosts('ofPieChart','custSplit serLines');
hosts('barChart','serLines');
hosts('surfaceChart surface3DChart','bandFmts');
hosts('bandFmts','bandFmt');
hosts('lineChart stockChart','upDownBars hiLowLines');
hosts('lineChart line3DChart stockChart areaChart area3DChart','dropLines');
hosts('upDownBars','upBars downBars');
hosts(axes,'scaling title majorGridlines minorGridlines');
hosts('valAx','dispUnits');
hosts('dispUnits','dispUnitsLbl');
hosts('bandFmt upBars downBars dropLines hiLowLines majorGridlines minorGridlines serLines leaderLines ser dPt marker pivotFmt','spPr');
hosts('spPr','a:ln a:solidFill');
hosts('a:ln','a:solidFill');
hosts('legendEntry','txPr');
hosts('txPr','a:p');
hosts('a:p','a:pPr');
const multiple = new Set(('ser dPt trendline errBars secondPiePt dLbl bandFmt pivotFmt serLines legendEntry a:p '
  + plotNames + ' ' + axes).split(' '));

function bindings(root:Element) {
  const result:Binding[]=[];
  const namespace=root.name.namespaceUri;
  if (root.name.localName!=='chartSpace' || (namespace!==ns.chart && namespace!==ns.strictChart)) return result;
  const drawing=namespace===ns.chart ? ns.drawingml : ns.strictDrawingml;
  function visit(node:Element,parent:string,location:string) {
    const seen=new Map<string,number>();
    const members=containers.get(parent);
    for (const child of node.children) {
      if (child.kind!=='element') continue;
      const {namespaceUri,localName}=child.name;
      const field=namespaceUri===namespace ? localName : namespaceUri===drawing ? 'a:'+localName : undefined;
      if (!field) continue;
      const ordinal=seen.get(field) ?? 0;
      seen.set(field,ordinal+1);
      const key=location+field+(multiple.has(field)?'['+ordinal+']':'');
      const schema=rules.get(parent+'/'+field);
      if (schema) for (const [attribute,rule] of schema) {
        const raw=getOoxmlAttribute(child,'',attribute);
        if (raw!==undefined || rule.initial!==undefined) {
          result.push({node:child,attribute,rule,...optionalField('raw', raw),key:key+(attribute==='val'?'':'@'+attribute)});
        }
      }
      if (members?.has(field)) visit(child,field,key+'.');
    }
  }
  visit(root,'chartSpace','');
  return result;
}

function accepts(rule:Rule,value:unknown):value is Scalar {
  switch (rule.type) {
    case 'choice':return typeof value==='string' && Boolean(rule.choices?.includes(value));
    case 'string':return typeof value==='string' && value.length<=4096 && !/[\u0000-\u001f\ufffe\uffff]/u.test(value);
    case 'rgb':return typeof value==='string' && /^[A-Fa-f0-9]{6}$/u.test(value);
    case 'flag':return typeof value==='boolean';
    case 'paper':return typeof value==='number' && Number.isInteger(value) && value>=1 && value<=118 && value!==48 && value!==49;
    default:return typeof value==='number' && Number.isFinite(value) && (rule.type==='decimal'||Number.isSafeInteger(value))
      && (rule.low===undefined || value>=rule.low) && (rule.high===undefined || value<=rule.high);
  }
}

function projection(binding:Binding,strict:boolean):Option|undefined {
  const {rule,key,raw}=binding;
  let value:unknown=raw??rule.initial;
  if (raw!==undefined) {
    const trimmed=raw.trim();
    if (rule.type==='flag') value=/^(1|true)$/u.test(trimmed)?true:/^(0|false)$/u.test(trimmed)?false:undefined;
    else if (rule.type==='integer'||rule.type==='paper') value=/^[+-]?\d+$/u.test(trimmed)?Number(trimmed):undefined;
    else if (rule.type==='percentage') {
      if (/^\d+%$/u.test(raw)) value=Number(raw.slice(0,-1));
      else if (!strict && /^\+?\d+$/u.test(trimmed) && Number(trimmed)<=uint) value=Number(trimmed);
      else return;
    } else if (rule.type==='decimal') value=/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/u.test(trimmed)?Number(trimmed):undefined;
  }
  if (!accepts(rule,value)) return;
  return {key,value,...(raw===undefined?{defaulted:true as const}:{}),...(rule.type==='percentage'?{unit:'percent' as const}:{})};
}

export function wordChartOptions(root:Element):Option[] {
  const strict=root.name.namespaceUri===ns.strictChart;
  return bindings(root).flatMap(item=>projection(item,strict)??[]);
}

// Resolve all targets before the first mutation. A mismatched expected value
// or ambiguous/unknown scope must not partially change a different series.
export function setWordChartOptions(root:Element,options:unknown) {
  if (!isList(options) || !options.length || options.length>256) throw new TypeError('Specify 1–256 chart options');
  const scoped=new Map<string,Binding|undefined>();
  for(const item of bindings(root)) scoped.set(item.key,scoped.has(item.key)?undefined:item);
  const used=new Set<string>();
  const updates=options.map((change:unknown)=>{
    if (!change || typeof change!=='object' || !('key' in change) || typeof change.key!=='string' ||
        !('value' in change) || !('expected' in change)) throw new TypeError('Invalid DOCX chart option');
    const match=scoped.get(change.key);
    if (!match || used.has(match.key)) throw new TypeError('Missing, ambiguous or repeated DOCX chart option');
    used.add(match.key);
    const initial=projection(match,root.name.namespaceUri===ns.strictChart);
    if (!initial || initial.value!==change.expected) throw new Error('Stale or invalid DOCX chart option '+match.key);
    if (!accepts(match.rule,change.value)) throw new TypeError('Invalid value for DOCX chart option '+match.key);
    const value=change.value;
    if (match.key==='protection.selection' && initial.value===true && !value)
      throw new Error('Chart options cannot remove an existing selection lock');
    const raw=match.rule.type==='flag' ? (value?'1':'0')
      : match.rule.type==='percentage' ? value+'%' : String(value);
    return {...match,encoded:raw,same:value===initial.value};
  });
  for (const {node,attribute,encoded,same} of updates) if (!same) {
    setOoxmlAttribute(node,ooxmlName('',attribute,''),encoded);
  }
}
