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
import type { XlsxDateSystem } from '@mokrew/xlsx-shared/date-serial';
import { XLSX_DYNAMIC_FILTER_TYPES } from './filter.js';
import { xlsxSerialToDateTime, xlsxIsoDateSerial } from './dateSerial.js';
import { OOXML_NAMESPACE as ns } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements, getOoxmlAttribute, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';

type Name = { namespaceUri:string; localName:string; prefix:string; qualifiedName:string };
type Element = { name:Name; attributes:Array<{name:Name;value:string}> };

// DrawingML's old integer percentages are thousandths of one percent.
// The ChartML attributes below instead use whole percentages. Never scale
// positions, angles, or attributes selected only by their local name.
const drawingPercent = new Map<string,Set<string>>();
function percentageFields(elements:string, fields:string) {
  for (const element of elements.split(' ')) {
    const attributes = drawingPercent.get(element) ?? new Set<string>();
    for (const field of fields.split(' ')) attributes.add(field);
    drawingPercent.set(element, attributes);
  }
}
percentageFields('alpha alphaMod alphaOff hueMod shade tint spcPct buSzPct', 'val');
for (const channel of ['blue','green','red','sat','lum']) percentageFields(channel+' '+channel+'Mod '+channel+'Off','val');
percentageFields('scrgbClr','r g b');
percentageFields('hslClr hsl','sat lum');
percentageFields('fillRect fillToRect srcRect tileRect','l t r b');
percentageFields('camera','zoom');
percentageFields('alphaBiLevel biLevel','thresh');
percentageFields('alphaModFix tint','amt');
percentageFields('alphaRepl','a');
percentageFields('lum','bright contrast');
percentageFields('outerShdw reflection xfrm tile','sx sy');
percentageFields('reflection','stA stPos endA endPos');
percentageFields('relOff','tx ty');
percentageFields('gs','pos');
percentageFields('miter','lim');
percentageFields('ds','d sp');
percentageFields('normAutofit','fontScale lnSpcReduction');
percentageFields('defRPr endParaRPr rPr','baseline');

const diagramPercent = new Set(['custScaleX','custScaleY','custLinFactX','custLinFactY',
  'custLinFactNeighborX','custLinFactNeighborY','custRadScaleRad','custRadScaleInc']);
const chartPercent = new Set(['hPercent','depthPercent','thickness','gapDepth','gapWidth',
  'overlap','bubbleScale','holeSize','secondPieSize','lblOffset']);

export function convertStrictDrawingPercentages(element:Element) {
  const {namespaceUri,localName} = element.name;
  const plot = namespaceUri===ns.strictChart && chartPercent.has(localName);
  const fields = namespaceUri===ns.strictDrawingml ? drawingPercent.get(localName)
    : namespaceUri===ns.strictDiagram && localName==='prSet' ? diagramPercent : undefined;
  if (!plot && !fields) return;
  for (const attribute of element.attributes) {
    if (attribute.name.namespaceUri || !(plot ? attribute.name.localName==='val' : fields?.has(attribute.name.localName))) continue;
    if (/^[+-]?\d+$/u.test(attribute.value) && Number.isSafeInteger(Number(attribute.value))) {
      attribute.value = String(Number(attribute.value)/(plot ? 1 : 1000))+'%';
    }
  }
}

// The same local names occur in charts, extensions and unrelated spreadsheet
// elements. Restrict aliases to their declared host and refuse collisions.
export function convertSpreadsheetAliases(element:Element, sourceNamespace:string, calculationChain:boolean) {
  if (element.name.namespaceUri!==sourceNamespace) return;
  if (calculationChain && element.name.localName==='c') {
    const ref = element.attributes.find(a=>!a.name.namespaceUri && a.name.localName==='ref');
    if (ref) {
      if (getOoxmlAttribute(element,'','r')!==undefined) throw new Error('calcChain/c has both r and ref');
      ref.name = ooxmlName('','r','');
    }
  }
  if (element.name.localName!=='border') return;
  for (const [oldName,newName] of [['left','start'],['right','end']] as const) {
    const side = childOoxmlElements(element,sourceNamespace,oldName)[0];
    if (!side) continue;
    if (childOoxmlElements(element,sourceNamespace,newName).length) {
      throw new Error('border has both '+oldName+' and '+newName);
    }
    side.name = ooxmlName(side.name.prefix,newName,sourceNamespace);
  }
}

function isoBound(serial:number, dateSystem:XlsxDateSystem) {
  const value = xlsxSerialToDateTime(serial,dateSystem);
  if (value.kind!=='calendar') throw new Error('dynamicFilter bound is not an ISO calendar date: '+serial);
  const pad = (n:number)=>String(n).padStart(2,'0');
  const fraction = value.nanosecond ? '.'+String(value.nanosecond).padStart(9,'0').replace(/0+$/u,'') : '';
  const iso = [value.year,pad(value.month),pad(value.day)].join('-')+'T'+
    [value.hour,value.minute,value.second].map(pad).join(':')+fraction;
  if (xlsxIsoDateSerial(iso,dateSystem)!==serial) throw new Error('dynamicFilter cannot preserve serial '+serial);
  return iso;
}

// P4 §15.4.2.1 gives an authored ISO bound precedence over its serial
// counterpart. Monthly/quarterly categories have no stored range. The
// above/below-average threshold is a number, never a serial calendar day.
export function convertDynamicFilter(element:Element, dateSystem:XlsxDateSystem) {
  const read = (key:string) => getOoxmlAttribute(element,'',key);
  const type = read('type');
  if (!type || !XLSX_DYNAMIC_FILTER_TYPES.includes(type)) throw new Error('invalid dynamicFilter type '+(type ?? '<missing>'));
  if (type==='null') {
    if (read('maxVal')!==undefined) throw new Error('dynamicFilter null cannot retain maxVal in Strict');
    return;
  }
  if (type==='aboveAverage' || type==='belowAverage') {
    if (!read('val') || !Number.isFinite(Number(read('val'))) ||
        ['valIso','maxValIso','maxVal'].some(key=>read(key)!==undefined)) {
      throw new Error('dynamicFilter '+type+' requires a numeric val only');
    }
    return;
  }
  if (/^(?:Q[1-4]|M(?:[1-9]|1[0-2]))$/u.test(type)) {
    if (['val','maxVal','valIso','maxValIso'].some(key=>read(key)!==undefined)) {
      throw new Error('dynamicFilter '+type+' does not have date bounds');
    }
    return;
  }
  for (const key of ['val','maxVal']) {
    const number = read(key);
    if (read(key+'Iso')===undefined) {
      if (!number || !/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/u.test(number.trim())) {
        throw new Error('dynamicFilter '+type+' requires '+key+' or '+key+'Iso');
      }
      setOoxmlAttribute(element,ooxmlName('',key+'Iso',''),isoBound(Number(number),dateSystem));
    }
    setOoxmlAttribute(element,ooxmlName('',key,''),undefined);
  }
  const minimum=read('valIso'),maximum=read('maxValIso');
  if (minimum && maximum && xlsxIsoDateSerial(minimum,dateSystem)>=xlsxIsoDateSerial(maximum,dateSystem))
    throw new Error('dynamicFilter requires an increasing date interval');
}
