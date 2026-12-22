import {isDeepStrictEqual} from 'node:util';
import {readXlsxPartTree,writeXlsxPartTree} from '../opc/partTrees.js';
import {processMarkupCompatibility} from '@mokrew/document/opc/ooxml/mce';
import {OOXML_NAMESPACE as ns,SUPPORTED_XLSX_NAMESPACES} from '@mokrew/document/opc/ooxml/namespaces';
import {createXlsxXmlPartDraft,type XlsxXmlPart} from './xmlPart.js';
import type {XlsxPackageSource} from './packageSource.js';
import {activeGrid,resolveXlsxCells,resolveXlsxRows} from '../spreadsheet/worksheetGridXml.js';
import {formatXlsxCellReference,parseXlsxCellReference} from '../spreadsheet/cellReference.js';
import {hasGridBranches} from '../spreadsheet/gridBranchMarkup.js';
import type {XmlElement as Element} from '../spreadsheet/xmlMappedFields.js';

const mc=(e:Element,key:string)=>e.name.namespaceUri===ns.markupCompatibility && e.name.localName===key;
const elements=(e:Element)=>e.children.filter((n):n is Element=>n.kind==='element');
const xmlns=(a:Element['attributes'][number])=>a.name.namespaceUri===ns.xmlns;
const whitespace=(e:Element)=>e.children.every(n=>n.kind==='element'||n.kind==='text'&&!n.value.trim());
type Pick={selected:number|'fallback'|null; choices:{requires:{prefix:string;namespace:string}[]}[]};
type Selection={container:number;branch:number;selected:Pick['selected'];requires:string[];safe:boolean;
  choices?:Pick['choices'];mirrors?:number[];competing?:boolean;unavailable?:boolean;unsafeObjects?:string[]};
// Preserve unrelated sibling payloads. A foreign reference in a branch
// requires a format-aware mover before the grid can be relocated.
function mayContainAddress(node:Element):boolean {
  const ref=/(?:^|[^\w])\$?[A-Z]{1,3}\$?[1-9][0-9]*(?:$|[^\w])/iu;
  return node.attributes.some(a=>!xmlns(a)&&(/^(?:r|ref|sqref|formula|range|address|anchor)$/iu.test(a.name.localName)||ref.test(a.value))) ||
    node.children.some(n=>n.kind==='element'?mayContainAddress(n):n.kind==='text'&&ref.test(n.value));
}
const cache=new WeakMap<XlsxXmlPart,Selection|null>();

// Read only worksheet-level grids from the immutable source AST. Never
// descend into drawings, extLst or arbitrary vendor payloads looking for grids.
function selection(part:XlsxXmlPart):Selection|null {
  const root:Element=part.tree.children.find((n:Element)=>n.kind==='element')!;
  if(!root || root.name.localName!=='worksheet')return null;
  const data=(e:Element)=>e.name.localName==='sheetData' && e.name.namespaceUri===root.name.namespaceUri;
  const children=elements(root);
  const unsafe:Selection={container:-1,branch:-1,safe:false,selected:null,requires:[]};
  const direct=children.find(data);
  if(direct)return hasGridBranches(direct,root.name.namespaceUri)?unsafe:null;
  const choices=new Map<Element,Pick>();
  const grids=new Map<Element,Element>();
  const projected=processMarkupCompatibility(part.tree,SUPPORTED_XLSX_NAMESPACES,{
    onAlternate:(pick:Pick,node:Element)=>choices.set(node,pick),
    onElement:(source:Element,view:Element)=>{if(data(source))grids.set(view,source);},
  });
  const view:Element=projected.children.find((n:Element)=>n.kind==='element')!;
  const selectedGrid=elements(view).find(data);
  const source=selectedGrid && grids.get(selectedGrid);
  if(!source){
    for(const [container,node] of children.entries()){
      const pick=choices.get(node);
      if(pick && elements(node).some(member=>elements(member).some(data)))
        return {...unsafe,container,selected:pick.selected,choices:pick.choices,unavailable:true};
    }
    return null;
  }
  for(const [container,wrapper] of children.entries()){
    const pick=choices.get(wrapper);
    if(!pick || pick.selected===null)continue;
    const members=elements(wrapper);
    const branch=pick.selected==='fallback'?members.findIndex(m=>mc(m,'Fallback')):pick.selected;
    const active=members[branch];
    if(!active || !elements(active).includes(source))continue;
    // With a populated alternative, a sibling payload or branch-level MCE
    // instructions, promoting just the grid would discard authored semantics.
    const safe=!hasGridBranches(source,root.name.namespaceUri) && wrapper.attributes.every(xmlns) && whitespace(wrapper) &&
      members.every((member,i)=>{
        if(!mc(member,'Choice')&&!mc(member,'Fallback'))return false;
        if(!whitespace(member)||!member.attributes.every(a=>xmlns(a)||
            (mc(member,'Choice')&&!a.name.namespaceUri&&a.name.localName==='Requires')))return false;
        const payload=elements(member);
        if(i===branch)return payload.length===1 && payload[0]===source;
        return payload.length===0 || (payload.length===1 && data(payload[0]!) && !elements(payload[0]!).length &&
          whitespace(payload[0]!) && payload[0]!.attributes.every(xmlns));
      });
    const unsafeObjects=members.flatMap(member=>elements(member)
      .filter(node=>!data(node)&&mayContainAddress(node)).map(e=>e.name.qualifiedName));
    const mirrors:number[]=[];
    let competing=false;
    for(const [i,member] of members.entries()){
      if(i===branch)continue;
      for(const other of elements(member).filter(data)){
        if(!elements(other).length && whitespace(other))continue;
        // Permit synchronization only for identical grids with the same namespace
        // bindings. A payload outside the grid is never a candidate for overwrite.
        if(!hasGridBranches(source,root.name.namespaceUri) && isDeepStrictEqual(source,other)
            && elements(member).filter(data).length===1
            && isDeepStrictEqual(member.attributes.filter(xmlns),active.attributes.filter(xmlns))
            && !member.attributes.some(a=>a.name.namespaceUri===ns.markupCompatibility))
          mirrors.push(i);
        else competing=true;
      }
    }
    return {container,branch,safe,selected:pick.selected,choices:pick.choices,mirrors,competing,unsafeObjects,
      requires:pick.choices[branch]?.requires.map(r=>r.namespace)??[]};
  }
  // Nested wrappers need a separate proof for the enclosing scopes.
  return unsafe;
}
function locate(part:XlsxXmlPart){
  if(!cache.has(part))cache.set(part,selection(part));
  return cache.get(part);
}

// The active branch uses authored grid coordinates. Read the other branches
// only from their XML AST and never import their values into the active model.
type Origin={branch:number|'fallback'|null;active:boolean;cells:string[];incomplete:boolean};
function origins(part:XlsxXmlPart,match:Selection,cells:ArrayLike<{reference:string}>):Origin[] {
  const limit=32;
  const active:Origin={branch:match.selected,active:true,cells:[],incomplete:cells.length>limit};
  for(let i=0;i<Math.min(limit,cells.length);i++)active.cells.push(cells[i]!.reference);
  const result=[active];
  if(match.container<0)return result;
  const root:Element=part.tree.children.find((n:Element)=>n.kind==='element')!;
  const wrapper=elements(root)[match.container]!;
  const namespace=root.name.namespaceUri;
  for(const [index,member] of elements(wrapper).entries()){
    if(index===match.branch)continue;
    const branch:Origin={branch:mc(member,'Fallback')?'fallback':index,active:false,cells:[],incomplete:false};
    result.push(branch);
    try{
      for(const grid of elements(member)){
        if(grid.name.namespaceUri!==namespace||grid.name.localName!=='sheetData'){
          branch.incomplete=true;
          continue;
        }
        if(hasGridBranches(grid,namespace))branch.incomplete=true;
        for(const row of resolveXlsxRows(grid,namespace)){
          if(branch.cells.length===limit){branch.incomplete=true;break;}
          for(const cell of resolveXlsxCells(row.element,row.index,namespace)){
            if(branch.cells.length===limit){branch.incomplete=true;break;}
            branch.cells.push(cell.address);
          }
        }
      }
    }catch{
      // Inactive, malformed content must still block export without invalidating the live grid.
      branch.incomplete=true;
    }
  }
  return result;
}

export function worksheetBranchRisk(part:XlsxXmlPart|undefined,sheetId:string,cells:ArrayLike<{reference:string}>) {
  const match=part && locate(part);
  if(!match || !part)return;
  return {sheetId,cell:'',kind:'worksheetBranch' as const,cellCount:cells.length,partPath:part.path,
    origins:origins(part,match,cells),
    selected:match.selected,requires:[...match.requires],canProject:match.safe,
    issues:[{name:'sheetData',risk:'worksheet-data-loss',severity:'critical'}]};
}

// Only the detached export receives new XML part drafts. Grid edits still
// materialize through the normal workbook writer on this same AST revision.
export function projectWorksheetBranches<T extends {source:XlsxPackageSource}>(
  ast:T,paths:readonly string[]){
  if(!paths.length)return ast;
  const parts=new Map(ast.source.xmlParts);
  for(const path of paths){
    const part=parts.get(path);
    const match=part && locate(part);
    if(!part||!match?.safe)throw Object.assign(new Error('不能安全展开工作表数据分支'),{code:'XLSX_UNSAFE_COMPATIBLE_COPY',path});
    const draft=createXlsxXmlPartDraft(part);
    const root:Element=draft.tree.children.find((n:Element)=>n.kind==='element')!;
    const wrapper=elements(root)[match.container]!;
    const branch=elements(wrapper)[match.branch]!;
    const grid=elements(branch)[0]!;
    for(const parent of [branch,wrapper])for(const attr of parent.attributes){
      if(xmlns(attr)&&!grid.attributes.some(a=>a.name.qualifiedName===attr.name.qualifiedName))
        grid.attributes.push(attr);
    }
    root.children[root.children.indexOf(wrapper)]=grid;
    parts.set(path,draft.commit());
  }
  return {...ast,source:{...ast.source,xmlParts:parts}};
}

// These commands can stage deferred grid edits. Reject an ambiguous write
// at the transaction boundary, before the revision or history is published.
const gridStructure=new Set([
  'sheet.insertRows','sheet.insertColumns','sheet.deleteRows','sheet.deleteColumns',
  'sheet.moveRows','sheet.moveColumns','sheet.insertCells','sheet.deleteCells',
  'sheet.sortRange','sheet.setRowProperties','sheet.setRangeStyle','sheet.autoFitRows',
  'sheet.removeDuplicates','sheet.textToColumns','sheet.setAutoFilterColumn','sheet.filterRange',
]);
const scalar=new Set(['sheet.setCell','sheet.setTypedCell','sheet.setRange']);
// A whole row or cell inside an alternate can accept a scalar edit in
// place. Moving the address would also require moving the dormant branch.
type WrappedCell={row:number;column:number;nestedValue:boolean};
const wrappedCells=new WeakMap<XlsxXmlPart,WrappedCell[]>();
function wrappedValues(part:XlsxXmlPart) {
  const prior=wrappedCells.get(part);
  if(prior)return prior;
  const root:Element=part.tree.children.find((e:Element)=>e.kind==='element')!;
  const ns=root.name.namespaceUri;
  const grid=activeGrid(root,ns);
  const cells:WrappedCell[]=[];
  if(!grid?.columns||!grid.rows||!grid.parents)return cells;
  for(const [row,columns] of grid.columns){
    const sourceRow=grid.rows.get(row);
    const wrappedRow=grid.parents.get(sourceRow)!==grid.originalData;
    for(const [column,cell] of columns){
      const nestedValue=hasGridBranches(cell,ns);
      if(nestedValue||wrappedRow||grid.parents.get(cell)!==sourceRow)cells.push({row,column,nestedValue});
    }
  }
  wrappedCells.set(part,cells);
  return cells;
}

type BranchBook={
  source:XlsxPackageSource;
  worksheets:ReadonlyMap<string,{name:string;partPath?:string}>;
};
type GridInput={kind:string;sheet?:string;sheetId?:string;cell?:string;startCell?:string;values?:unknown[][]};
export function assertGridBranchEdit(ast:BranchBook,input:GridInput) {
  if(input.kind==='sheet.moveRange'||input.kind==='sheet.moveCell'||input.kind==='sheet.copyRange'||input.kind==='sheet.copyCell'){
    const move=input as GridInput & {sourceSheetId:string;destinationSheetId:string};
    if(input.kind.startsWith('sheet.move'))assertGridBranchEdit(ast,{kind:'sheet.deleteCells',sheetId:move.sourceSheetId});
    assertGridBranchEdit(ast,{kind:'sheet.insertCells',sheetId:move.destinationSheetId});
    return;
  }
  const write=scalar.has(input.kind);
  if(!write&&!gridStructure.has(input.kind))return;
  const name=input.sheetId??input.sheet;
  if(!name)return;
  const ws=ast.worksheets.get(name)??[...ast.worksheets.values()].find(s=>s.name===name);
  const part=ws?.partPath && ast.source.xmlParts.get(ws.partPath);
  if(!part)return;
  const match=locate(part);
  if(!match||match.safe)return;
  if(!write&&match.unsafeObjects?.length)throw Object.assign(
    new Error('未选分支的 '+match.unsafeObjects.join('、')+' 含未知地址，无法安全地移动。'),
    {code:'XLSX_NESTED_GRID_BRANCH',path:part.path,objects:match.unsafeObjects});
  if(match.mirrors?.length&&!match.competing)return;
  // A scalar update confined to a complete, same-address grid can be
  // retained in that grid alone. A missing peer has no such guarantee.
  if(match.unavailable || (match.competing && write && !branchSummary(part)?.sameAddresses))throw Object.assign(
    new Error('数据分支内容冲突或数据来源不可用，无法同步改写。'),
    {code:'XLSX_GRID_CONFLICT',path:part.path,coordinates:branchSummary(part)?.differences.map(d=>d.cell)});

  const affected=wrappedValues(part);
  let hits=affected;
  if(write){
    const cells=affected.filter(hit=>hit.nestedValue);
    if(!cells.length)return;
    const start=parseXlsxCellReference((input.startCell??input.cell)!);
    const height=input.values?.length??1,width=input.values?.[0]?.length??1;
    hits=cells.filter(({row,column})=>row>=start.row&&row<start.row+height&&
      column>=start.column&&column<start.column+width);
    if(!hits.length)return;
  }
  const coordinates=hits.slice(0,32).map(cell=>formatXlsxCellReference(cell));
  const location=coordinates.length ? ws!.name+'!'+coordinates.join('、')+' ' : '';
  throw Object.assign(new Error(location+'工作表包含嵌套或多组兼容数据，无法安全地改写此区域。'),
    {code:'XLSX_NESTED_GRID_BRANCH',path:part.path,coordinates});
}

// This public summary deliberately contains neither formulas nor source text.
// Branches are kept in source order. Compare the original representations of
// cells, including storage types, styles and metadata, before any projection.
type Difference={cell:string;branch:number|'fallback';reason:'different'|'active-only'|'alternative-only'};
export function branchSummary(part:XlsxXmlPart|undefined) {
  if(!part)return;
  let match;
  try { match=locate(part) } catch { return }
  if(!match || match.container<0)return;
  const {container,branch,selected,requires,safe,unavailable,mirrors,competing,choices}=match;
  const root:Element=part.tree.children.find((n:Element)=>n.kind==='element')!;
  const members=elements(elements(root)[container]!);
  const differences:Difference[]=[];
  const maps=members.map((member,i)=>{
    const cells=new Map<string,Element>();
    const fallback=mc(member,'Fallback');
    let rows=0,complete=true;
    for(const grid of elements(member)) {
      if(grid.name.localName!=='sheetData'||grid.name.namespaceUri!==root.name.namespaceUri)continue;
      try{
        if(hasGridBranches(grid,root.name.namespaceUri))complete=false;
        for(const row of resolveXlsxRows(grid,root.name.namespaceUri)){
          rows++;
          for(const cell of resolveXlsxCells(row.element,row.index,root.name.namespaceUri)){
            if(cells.has(cell.address))complete=false;
            cells.set(cell.address,cell.element);
          }
        }
      }catch{complete=false}
    }
    const namespaces=choices?.[i]?.requires.map(r=>r.namespace)??[];
    return {cells,info:{branch:fallback?'fallback' as const:i,active:branch===i,requires:namespaces,
      supported:fallback||namespaces.length>0&&namespaces.every(uri=>(SUPPORTED_XLSX_NAMESPACES as ReadonlySet<string>).has(uri)),
      rows,count:cells.size,complete,mirrored:mirrors?.includes(i)??false}};
  });
  const active=maps[branch]?.cells;
  let differenceCount=0,sameAddresses=!!active&&maps.every(m=>m.info.complete);
  if(active && competing)for(const [i,{cells,info}] of maps.entries()){
    if(i===branch || info.mirrored)continue;
    const add=(cell:string,reason:Difference['reason'])=>{
      if(reason!=='different')sameAddresses=false;
      if(++differenceCount<=100)differences.push({cell,reason,branch:info.branch});
    };
    for(const [cell,node] of active) {
      if(!cells.has(cell))add(cell,'active-only');
      else if(!isDeepStrictEqual(node,cells.get(cell)))add(cell,'different');
    }
    for(const cell of cells.keys())if(!active.has(cell))add(cell,'alternative-only');
  }
  return {partPath:part.path,selected,requires,canProject:safe,unavailable:!!unavailable,
    competing:!!competing,sameAddresses,unsafeObjects:match.unsafeObjects,candidates:maps.map(m=>m.info),differences,differenceCount};
}

export function gridSourceState(part:XlsxXmlPart|undefined,sheet:{opaqueSource?:boolean;cells:ArrayLike<unknown>;
    pages?:{rowStatus:(row:number)=>string}},row?:number){
  if(sheet.opaqueSource)return branchSummary(part)?.unavailable?'capability-gated':'unreadable';
  const match=part&&locate(part);
  if(match?.competing)return 'competing';
  if(match?.unavailable)return 'capability-gated';
  if(sheet.pages && row!==undefined)return sheet.pages.rowStatus(row);
  return sheet.cells.length?'loaded':'empty';
}

// A structural command rebases formula references in every authored branch
// before it moves cells in the active grid. A peer may therefore already carry
// the new expressions. Accept only those precise edits to the prior replica.
function onlyRebasedFormulas(before:Element,peer:Element,grid:Element) {
  const namespace=before.name.namespaceUri;
  const rows=(node:Element,name:string)=>elements(node).filter(n=>n.name.namespaceUri===namespace&&n.name.localName===name);
  const formulas=(data:Element)=>rows(data,'row').flatMap(row=>rows(row,'c').flatMap(c=>rows(c,'f')));
  const revised=structuredClone(peer);
  const source=formulas(before),replacement=formulas(revised);
  if(replacement.length!==source.length)return false;
  const available=new Map<string,number>();
  for(const f of formulas(grid)){
    const key=JSON.stringify(f);
    available.set(key,(available.get(key)??0)+1);
  }
  for(const [i,item] of replacement.entries()){
    const prior=source[i]!;
    if(isDeepStrictEqual(item,prior))continue;
    const key=JSON.stringify(item),count=available.get(key)??0;
    if(!count||[...item.children,...prior.children].some(n=>n.kind!=='text'))return false;
    available.set(key,count-1);
    item.children=prior.children;
  }
  return isDeepStrictEqual(revised,before);
}

// Apply the same editor-approved grid projection to exact replicas. Resolve the
// active node again in the draft because structural edits can insert siblings.
export function synchronizeGridBranches(parts:ReadonlyMap<string,XlsxXmlPart>,entries:Map<string,Uint8Array>,
    prior?:ReadonlyMap<string,XlsxXmlPart|Uint8Array>) {
  for(const [path,original] of parts){
    // Number formats and pending scalar edits are bound before a structural
    // command. Compare the peer to the state just before that command.
    const staged=prior?.get(path);
    const part=staged&&!(staged instanceof Uint8Array)?staged:original;
    const sourceRoot=part.tree.children.find((n:Element)=>n.kind==='element') as Element|undefined;
    if(sourceRoot?.name.localName!=='worksheet'||!elements(sourceRoot).some(e=>mc(e,'AlternateContent')))continue;
    let baseline;
    try{ baseline=locate(part) }catch{ continue }
    if(!baseline?.mirrors?.length || baseline.competing || !entries.has(path))continue;
    const tree=readXlsxPartTree(entries,path);
    const root:Element=tree.children.find((n:Element)=>n.kind==='element')!;
    const grid=activeGrid(root,root.name.namespaceUri,false)?.originalData;
    const wrapper=elements(root).find(e=>mc(e,'AlternateContent')&&elements(e).some(m=>elements(m).includes(grid)));
    const fail=()=>Object.assign(new Error('工作表分支关系已改变，无法无损同步。'),{code:'XLSX_GRID_CONFLICT',path});
    if(!grid||!wrapper)throw fail();
    const members=elements(wrapper);
    if(!members[baseline.branch]||!elements(members[baseline.branch]!).includes(grid))throw fail();
    const source=elements(sourceRoot)[baseline.container]!;
    let changed=false;
    const data=(e:Element)=>e.name.localName==='sheetData'&&e.name.namespaceUri===root.name.namespaceUri;
    for(const index of baseline.mirrors){
      const member=members[index];
      const before=elements(elements(source)[index]!).find(data);
      const peer=member&&elements(member).find(data);
      if(!member || !peer)throw fail();
      if(isDeepStrictEqual(peer,grid))continue;
      if(!before||!isDeepStrictEqual(peer,before)&&!onlyRebasedFormulas(before,peer,grid))throw fail();
      member.children[member.children.indexOf(peer)]=structuredClone(grid);
      changed=true;
    }
    if(changed)writeXlsxPartTree(entries,path,tree);
  }
}
