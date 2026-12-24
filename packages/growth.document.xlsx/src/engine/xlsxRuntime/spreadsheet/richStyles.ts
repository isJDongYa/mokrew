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
import { isObject } from '@mokrew/contracts/field-values';
import type { OoxmlContentTypesModel } from '@mokrew/document/opc/ooxml/index';
import { childOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { SUPPORTED_XLSX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { inspectXlsxPartTree } from '../opc/partTrees.js';
import { decodeSpreadsheetText } from './spreadsheetText.js';
import { parseDifferentialFormat, parseXlsxStylesModel } from './styles.js';
import type { XmlElement as Element } from './xmlMappedFields.js';

export const XLSX_RICH_STYLES_RELATIONSHIP = 'http://schemas.microsoft.com/office/2017/06/relationships/richStyles';
export const XLSX_RICH_STYLES_CONTENT_TYPE = 'application/vnd.ms-excel.richStyles+xml';
const ns = 'http://schemas.microsoft.com/office/spreadsheetml/2017/richdata2';
const x = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';

const supported = new Set([...SUPPORTED_XLSX_NAMESPACES, ns]);

type Graph = {contentTypes: OoxmlContentTypesModel; relationshipSets: readonly {sourcePart: string; relationships: readonly {
  id:string; type:string; targetMode:string; resolvedTarget:string;
}[]}[]};
type RecordFields = {index:number; entries:readonly {key:string; valueType:string; value:unknown}[]};
type RichCatalog = {
  dataPart:string; structurePart:string; bagsPart?:string; bagStructuresPart?:string;
  values:readonly RecordFields[]; supportingPropertyBags:readonly RecordFields[];
};
type Property = {index:number; name:string; type:'b'|'i'|'n'|'s'};
type Style = {index:number; dxfId?:number; differentialFormat?:ReturnType<typeof parseDifferentialFormat>;
  properties:readonly (Property & {raw:string;value:string|number|boolean})[]};

function attr(element:Element, name:string):string|undefined {
  return getOoxmlAttribute(element, '', name);
}
function unsigned(raw:string|undefined, label:string) {
  if (!raw || !/^\+?\d+$/.test(raw.trim()) || Number(raw) > 0xffff_ffff)
    throw new Error('XLSX rich style invalid unsigned integer: '+label);
  return Number(raw);
}
function elements(parent:Element):Element[] {
  return childOoxmlElements(parent, undefined, undefined);
}
function checkMarkup(element:Element, allowed:readonly string[]) {
  const unexpected = element.attributes.find(({name}) => !name.namespaceUri && !allowed.includes(name.localName));
  if (unexpected) throw new Error('XLSX rich style invalid attribute '+unexpected.name.qualifiedName);
  if (element.name.localName !== 'rpv' && element.children.some(child =>
    (child.kind === 'text' || child.kind === 'cdata') && child.value.trim()))
    throw new Error('XLSX rich style unexpected text in '+element.name.localName);
}
function children(parent:Element|undefined, name:string, uri=ns):Element[] {
  if (!parent) return [];
  const items = elements(parent);
  if ((!items.length && (name === 'rPr' || name === 'rSty')) || items.some(item => item.name.namespaceUri !== uri || item.name.localName !== name))
    throw new Error('XLSX rich style expected '+name+' in '+parent.name.localName);
  return items;
}
function property(element:Element, index:number):Property {
  checkMarkup(element, ['n','t']);
  const name = attr(element, 'n');
  const type = attr(element, 't');
  if (name === undefined || !type || !['b','i','n','s'].includes(type) || elements(element).length)
    throw new Error('XLSX rich style invalid property definition at '+index);
  return Object.freeze({index, name:decodeSpreadsheetText(name), type:type as Property['type']});
}
function scalar(raw:string, field:Property) {
  const text = raw.trim();
  switch (field.type) {
    case 'b':
      if (text === 'true' || text === '1') return true;
      if (text === 'false' || text === '0') return false;
      break;
    case 'i':
      if (/^[+-]?\d+$/.test(text) && Number.isSafeInteger(Number(text))) return Number(text);
      break;
    case 'n':
      if (/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?$/.test(text) && Number.isFinite(Number(text))) return Number(text);
      break;
    case 's': return raw;
  }
  throw new Error('XLSX rich style invalid '+field.type+' value for '+field.name);
}
function readPropertyValue(element:Element, fields:readonly Property[]) {
  checkMarkup(element, ['i']);
  const index = unsigned(attr(element, 'i'), 'rpv.i');
  const field = fields[index];
  if (!field) throw new Error('XLSX rich style property index out of range: '+index);
  if (elements(element).length) throw new Error('XLSX rich style rpv cannot have child elements');
  const raw = element.children.map(node => node.kind === 'text' || node.kind === 'cdata' ? node.value : '').join('');
  return Object.freeze({...field, raw, value:scalar(raw,field)});
}

// MS-XLSX §2.3.6.3. Keys identify the formatted field, not the bag ordinal.
// _Self is virtual, so it can occur even when no such field is serialized.
function bind(value:RecordFields, bags:readonly RecordFields[], styles:readonly Style[]) {
  const format = value.entries.find(field => field.key === '_Format');
  if (!format) return undefined;
  if (format.valueType !== 'supportingPropertyBagReference')
    throw new Error('XLSX rich style _Format must refer to a supporting property bag');
  if(!isObject(format.value)||typeof format.value.index!=='number') throw new Error('Invalid XLSX style bag index');
  const bagIndex = format.value.index;
  const bag = bags[bagIndex];
  if (!bag) throw new Error('XLSX rich style missing _Format bag '+bagIndex);
  const fields = new Set(value.entries.map(field => field.key));
  const links = bag.entries.map(({key, value:index, valueType}) => {
    if (key !== '_Self' && !fields.has(key)) throw new Error('XLSX rich style unknown _Format key '+key);
    if ((valueType !== 'integer' && valueType !== 'number') || typeof index !== 'number' || !Number.isInteger(index) || !styles[index])
      throw new Error('XLSX rich style index out of range for _Format key '+key);
    return Object.freeze({key, styleIndex:index});
  });
  return Object.freeze({bagIndex, links:Object.freeze(links)});
}

export function parseXlsxRichStyles(entries:ReadonlyMap<string,Uint8Array>, model:Graph, context:RichCatalog) {
  const {bagsPart, values} = context;
  const links = model.relationshipSets.find(set => set.sourcePart === bagsPart)?.relationships
    .filter(item => item.type === XLSX_RICH_STYLES_RELATIONSHIP) ?? [];
  const link = links[0];
  if (!link) {
    if (values.some(value => value.entries.some(field => field.key === '_Format')))
      throw new Error('XLSX rich style relationship required by _Format is missing');
    return undefined;
  }
  const partPath = link.resolvedTarget;
  if (links.length !== 1 || !bagsPart || !context.bagStructuresPart || !context.dataPart || !context.structurePart
    || link.targetMode !== 'Internal' || !partPath || !entries.has(partPath)
    || ooxmlContentTypeForPart(model.contentTypes,partPath)?.toLowerCase() !== XLSX_RICH_STYLES_CONTENT_TYPE.toLowerCase())
    throw new Error('XLSX rich style relationship or content type is invalid: '+partPath);
  const tree = processMarkupCompatibility(inspectXlsxPartTree(entries, partPath), supported);
  const root = tree.children.find((child:{kind:string}) => child.kind === 'element') as Element|undefined;
  if (root?.name.namespaceUri !== ns || root.name.localName !== 'richStyleSheet')
    throw new Error('XLSX rich style root is invalid: '+partPath);
  checkMarkup(root, []);
  const order = ['dxfs','richProperties','richStyles','extLst'];
  const containers = new Map<string,Element>();
  let last = -1;
  for (const child of elements(root)) {
    const position = order.indexOf(child.name.localName);
    if (position <= last || child.name.namespaceUri !== ns)
      throw new Error('XLSX rich style invalid or misplaced element '+child.name.qualifiedName);
    checkMarkup(child, child.name.localName === 'dxfs' ? ['count'] : []);
    containers.set(child.name.localName, child);
    last = position;
  }
  for (const extension of children(containers.get('extLst'), 'ext', x)) {
    checkMarkup(extension, ['uri']);
    if (elements(extension).length !== 1) throw new Error('XLSX rich style invalid extension payload');
  }
  const dxfs = containers.get('dxfs');
  const local = children(dxfs, 'dxf', x).map(element => parseDifferentialFormat(element, x));
  const count = dxfs && attr(dxfs,'count');
  if (count !== undefined && unsigned(count,'dxfs.count') !== local.length)
    throw new Error('XLSX rich style dxfs.count mismatch');
  const properties = children(containers.get('richProperties'), 'rPr').map(property);
  // §2.6.170 specifies the Styles part for dxfid. Preserve §2.6.173's local
  // dxfs independently, even when it happens to contain the same indices.
  const records = children(containers.get('richStyles'), 'rSty');
  const stylesModel = records.some(record => attr(record,'dxfid') !== undefined) ? parseXlsxStylesModel(entries) : undefined;
  const styles:Style[] = records.map((record,index) => {
    checkMarkup(record, ['dxfid']);
    const raw = attr(record,'dxfid');
    const values = children(record,'rpv').map(item => readPropertyValue(item,properties));
    const style = {index, properties:Object.freeze(values)};
    if (raw === undefined) return Object.freeze(style);
    const dxfId = unsigned(raw,'rSty.dxfid');
    const differentialFormat = stylesModel?.differentialFormats[dxfId];
    if (!differentialFormat) throw new Error('XLSX rich style dxfid out of range: '+dxfId);
    return Object.freeze({...style, dxfId, differentialFormat});
  });
  const bindings = values.map(value => bind(value, context.supportingPropertyBags, styles));
  return Object.freeze({
    partPath, ownerPart:bagsPart, relationshipId:link.id,
    ...(stylesModel && {stylesPart:stylesModel.partPath}),
    properties:Object.freeze(properties), differentialFormats:Object.freeze(local),
    styles:Object.freeze(styles), bindings:Object.freeze(bindings),
  });
}
export type XlsxRichStyles = NonNullable<ReturnType<typeof parseXlsxRichStyles>>;
