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
import { itemAt } from '@mokrew/contracts/field-values';
import type { XlsxDateGroupItem, XlsxFilterOperator, XlsxSortConditionModel, XlsxRichValueScalar } from './spreadsheetTypes.js';
import { childOoxmlElements, getOoxmlAttribute, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import type { XmlElement as Element } from './xmlMappedFields.js';
import { decodeSpreadsheetText } from './spreadsheetText.js';

// MS-XLSX 2.2.4.12. The named-sheet-view vocabulary also has a richSortCondition.
// Only these URI, namespace and immediate host combinations have this meaning.
const ns = 'http://schemas.microsoft.com/office/spreadsheetml/2017/richdata2';
const uri = { filterColumn:'{68452572-C921-441B-96FD-77FB3E787301}', richSortCondition:'{0FC57C36-975A-43D2-8416-536B9B585D1B}' };
const attr = (item:Element,name:string): string|undefined => getOoxmlAttribute(item,'',name);
const children = (item:Element):Element[] => item.children.filter((node):node is Element=>node.kind==='element');
function payloads(list:Element, host:keyof typeof uri) {
  const matches:{ext:Element;item:Element}[]=[];
  for(const ext of children(list)) {
    const id = attr(ext,'uri')?.trim().toUpperCase();
    const payload = children(ext);
    const item=payload[0];
    if(!Object.values(uri).includes(id??'') && !payload.some(node=>node.name.namespaceUri===ns && Object.hasOwn(uri,node.name.localName)))continue;
    if(ext.name.namespaceUri!==list.name.namespaceUri || ext.name.localName!=='ext' || id!==uri[host] ||
       payload.length!==1 || !item || item.name.namespaceUri!==ns || item.name.localName!==host)
      throw new Error('XLSX rich data '+host+' extension URI, namespace or payload is invalid');
    matches.push({ext,item});
  }
  return matches;
}

function checkAttributes(item:Element,allowed:string[]) {
  for(const {name} of item.attributes)
    if(!name.namespaceUri && !allowed.includes(name.localName))throw new Error('XLSX rich '+item.name.localName+' unknown attribute '+name.localName);
  if(item.children.some(node=>node.kind!=='element' && node.value?.trim()))
    throw new Error('XLSX rich '+item.name.localName+' does not allow character data');
}

function text(item:Element,name:string,max:number) {
  const raw=attr(item,name);
  if(raw===undefined)return;
  const decoded=decodeSpreadsheetText(raw);
  if(Array.from(decoded).length>max)throw new Error('XLSX rich '+name+' exceeds '+max+' characters');
  return decoded;
}

// ST_RichFilterKey lengths count decoded characters. In particular, '#' may be
// data inside a counted segment, so a simple split('#') cannot parse this.
function keyOf(item:Element) {
  const key=text(item,'key',65535);
  if(key===undefined)return {};
  const points=Array.from(key);
  const keyPath:string[]=[];
  if(points[0]!=='#'){
    if(points.length>255)throw new Error('XLSX rich filter key exceeds 255 characters');
    keyPath.push(key);
  } else for(let i=0;i<points.length;){
    if(points[i++]!=='#')throw new Error('XLSX rich filter key requires a counted segment');
    const start=i;
    while(i<points.length && /^\d$/u.test(itemAt(points, i)))i++;
    if(i===start || points[i]!=='#')throw new Error('XLSX rich filter key segment length is invalid');
    const size=Number(points.slice(start,i).join(''));
    ++i;
    if(size>255 || i+size>points.length)throw new Error('XLSX rich filter key segment length is out of range');
    keyPath.push(points.slice(i,i+size).join(''));
    i+=size;
  }
  return {key,keyPath:Object.freeze(keyPath)};
}

function bool(item:Element,field:string) {
  const raw=attr(item,field)?.trim();
  if(raw===undefined || raw==='0' || raw==='false')return false;
  if(raw==='1' || raw==='true')return true;
  throw new Error('XLSX rich filter '+field+' is not a boolean');
}

type Parsed = {kind:string;conditions?:readonly {operator:XlsxFilterOperator;value?:string}[];dateGroups?:readonly XlsxDateGroupItem[]};
type ParseCriteria = (element:Element,namespace:string)=>Parsed | undefined;
const attributes:Record<string,string[]>={
  filters:[],customFilters:['and'],filter:['key','val','blank','nodata'],customFilter:['key','val','operator'],
  dateGroupItem:['key','year','month','day','hour','minute','second','dateTimeGrouping'],
  dynamicFilter:['key','type','val','valIso','maxVal','maxValIso'],top10:['key','top','percent','val','filterVal'],
};
export function readRichFilter(list:Element,parse:ParseCriteria) {
  const matches=payloads(list,'filterColumn');
  if(!matches.length)return;
  if(matches.length>1)throw new Error('XLSX duplicate rich filterColumn');
  const root=itemAt(matches, 0).item;
  checkAttributes(root,[]);
  const choices=children(root);
  const branch=choices[0];
  const family=branch?.name.localName??'empty';
  if(choices.length>1 || (branch && (branch.name.namespaceUri!==ns ||
    !['filters','customFilters','dynamicFilter','top10','extLst'].includes(family))))
    throw new Error('XLSX rich filterColumn requires a single supported criteria choice');
  const details={kind:'rich' as const,family,extensionUri:uri.filterColumn};
  if(!branch || family==='extLst')return Object.freeze(details);
  checkAttributes(branch,attributes[family]??[]);
  if(family==='dynamicFilter' || family==='top10') {
    const parsed=parse(branch,ns);
    if(!parsed) throw new Error('Invalid XLSX rich '+family);
    const {kind,...fields}=parsed;
    return Object.freeze({...details,...fields,...keyOf(branch)});
  }
  // CT_CustomRichFilters is a repeated choice. Its extension may come before
  // the custom criterion. CT_RichFilters permits only one trailing extension.
  const all=children(branch);
  if(all.some(node=>node.name.namespaceUri!==ns) || (family==='customFilters' ? all.length>2 :
      all.some((node,i)=>node.name.localName==='extLst' && i!==all.length-1)))
    throw new Error('XLSX rich '+family+' contains invalid children');
  const items=all.filter(node=>node.name.localName!=='extLst');
  const parsed=family==='customFilters' && !items.length ? undefined : parse({...branch,children:items},ns);
  let dateIndex=0;
  const conditions=items.map((item,i)=>{
    const kind=item.name.localName;
    checkAttributes(item,attributes[kind]??[]);
    const bound={kind,...keyOf(item)};
    if(kind==='dateGroupItem')return Object.freeze({...bound,...parsed?.dateGroups?.[dateIndex++]});
    const value=text(item,'val',65535);
    if(kind==='customFilter')return Object.freeze({...bound,...parsed?.conditions?.[i],...(value!==undefined && {value})});
    return Object.freeze({...bound,...(value!==undefined && {value}),blank:bool(item,'blank'),nodata:bool(item,'nodata')});
  });
  return Object.freeze({...details,conditions:Object.freeze(conditions),...(family==='customFilters' && {and:bool(branch,'and')}),
    ...(items.length!==all.length && {hasExtensions:true})});
}

export function richSortEntries(list:Element) {
  return payloads(list,'richSortCondition');
}
type KeyRange = {start:{column:number;row:number};end:{column:number;row:number}};
type SortKey = XlsxSortConditionModel;
export function richSortFields(item:Element,range:KeyRange,columnSort:boolean,condition:SortKey) {
  checkAttributes(item,['descending','sortBy','ref','customList','dxfId','iconSet','iconId','richSortKey']);
  const {sortBy,iconSet,iconId,differentialFormatId,customList,...rest}=condition;
  if(columnSort ? range.start.row!==range.end.row : range.start.column!==range.end.column)
    throw new Error('XLSX richSortCondition must reference one '+(columnSort?'row':'column'));
  if(differentialFormatId!==undefined && sortBy!=='cellColor' && sortBy!=='fontColor')
    throw new Error('XLSX richSortCondition dxfId requires a color sort');
  if((iconSet!==undefined || iconId!==undefined) && sortBy!=='icon')
    throw new Error('XLSX richSortCondition iconSet or iconId requires an icon sort');
  const richSortKey=text(item,'richSortKey',255);
  return Object.freeze({...rest,sortBy,extensionUri:uri.richSortCondition,...(richSortKey!==undefined && {richSortKey}),
    ...(iconSet!==undefined && {iconSet}),...(iconId!==undefined && {iconId}),
    ...(differentialFormatId!==undefined && {differentialFormatId}),
    ...(customList!==undefined && sortBy==='value' && {customList:decodeSpreadsheetText(customList)})});
}

export function rebaseRichSort(state:Element,spreadsheet:string,transform:(ref:string)=>string|undefined) {
  const list:Element|undefined=childOoxmlElements(state,spreadsheet,'extLst')[0];
  if(!list)return;
  for(const {ext,item} of richSortEntries(list)){
    const raw=attr(item,'ref');
    if(!raw)throw new Error('XLSX richSortCondition requires ref');
    const next=transform(raw.replace(/\$/gu,''));
    if(next===raw.replace(/\$/gu,'').toUpperCase())continue;
    if(next)setOoxmlAttribute(item,ooxmlName('','ref',''),next);
    else {
      list.children.splice(list.children.indexOf(ext),1);
      if(!children(list).length)state.children.splice(state.children.indexOf(list),1);
    }
  }
}

type RichEntry = {key:string;value:XlsxRichValueScalar};
type RichRecord = {entries:readonly RichEntry[]};
type FilterRule = Partial<XlsxDateGroupItem> & {kind?:string;keyPath?:readonly string[];blank?:boolean;nodata?:boolean;value?:number|string;
  operator?:XlsxFilterOperator;type?:string;filterValue?:number;top?:boolean;maximumValue?:number};
type RichCriteria = FilterRule & {family:string;conditions?:readonly FilterRule[];and?:boolean;hasExtensions?:boolean};
type Test = (value:number|string|boolean)=>boolean|undefined;
const missing=Symbol('no-key');
const unresolved=Symbol('unresolved-value');

function richValue(record:RichRecord|undefined,path:readonly string[]|undefined,records?:readonly RichRecord[]) {
  if(!path)return unresolved;
  let rich=record;
  for(let i=0;i<path.length;i++){
    const part=itemAt(path, i).toLowerCase();
    const entry=rich?.entries.find(({key})=>key.toLowerCase()===part);
    if(!entry)return missing;
    const value=entry.value;
    if(i===path.length-1)return typeof value==='object' ? unresolved : value;
    if(!value || typeof value!=='object' || !('kind' in value) || value.kind!=='richValueReference')return missing;
    if(!('index' in value) || typeof value.index!=='number' || !records?.[value.index])return unresolved;
    rich=records[value.index];
  }
  return missing;
}

// A foreign criterion or unavailable dynamic threshold must not expose a row
// hidden in the imported file. Never compare against the cell's fallback text.
export function compileRichFilter(rule:RichCriteria,records:readonly RichRecord[]|undefined,
  custom:(condition:FilterRule)=>Test,date:(condition:FilterRule)=>Test) {
  const all=rule.family==='customFilters' && rule.and;
  const tests=(rule.conditions??[rule]).map(condition=>{
    const {keyPath,kind}=condition;
    const compare:Test=kind==='customFilter' ? custom(condition) : kind==='dateGroupItem' ? date(condition) : value=>{
      if(kind==='filter'){
        if(value==='')return Boolean(condition.blank || condition.value==='');
        if(condition.value===undefined)return false;
        if(typeof value==='boolean')return condition.value===String(Number(value)) || String(condition.value).toLowerCase()===String(value);
        return String(value).toLowerCase()===String(condition.value).toLowerCase();
      }
      if(typeof value!=='number')return;
      if(rule.family==='top10' && rule.filterValue!==undefined)
        return rule.top ? value>=rule.filterValue : value<=rule.filterValue;
      if(rule.family==='dynamicFilter' && typeof rule.value==='number'){
        if(rule.type==='aboveAverage')return value>rule.value;
        if(rule.type==='belowAverage')return value<rule.value;
        if(rule.maximumValue!==undefined)return value>=rule.value && value<rule.maximumValue;
      }
      return undefined;
    };
    return (record?:RichRecord)=>{
      const value=richValue(record,keyPath,records);
      if(value===missing)return Boolean(condition.nodata);
      if(value===unresolved)return;
      return compare(value);
    };
  });
  return (record?:RichRecord)=>{
    if(!tests.length || rule.hasExtensions)return;
    let uncertain=false;
    for(const test of tests){
      const result=test(record);
      if(result===undefined)uncertain=true;
      else if(result!==Boolean(all))return result;
    }
    return uncertain ? undefined : Boolean(all);
  };
}

// Match only attributes which rebaseRichSort visits. Identical QNames under
// foreign extensions (including compatibility alternatives) remain protected.
export function richSortAnchors(tree:import('@mokrew/document/opc/ooxml/index').OoxmlXmlDocument) {
  const owned=new Set<object>();
  const root=tree.children.filter(item=>item.kind==='element').find(item=>item.name.localName==='worksheet');
  if(!root || (root.name.namespaceUri!==OOXML_NAMESPACE.spreadsheetml &&
      root.name.namespaceUri!==OOXML_NAMESPACE.strictSpreadsheetml))return owned;
  const first=(parent:Element|undefined,label:string):Element|undefined=>
    (parent && childOoxmlElements(parent,root.name.namespaceUri,label)[0]);
  const group=first(root,'customSheetViews');
  const views:Element[]=group ? childOoxmlElements(group,root.name.namespaceUri,'customSheetView') : [];
  for(const host of [root,...views]){
    for(const owner of [host,first(host,'autoFilter')]){
      const list=first(first(owner,'sortState'),'extLst');
      if(list)for(const {item} of richSortEntries(list))owned.add(item);
    }
  }
  return owned;
}
