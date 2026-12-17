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
type Selection={container:number;branch:number;selected:Pick['selected'];requires:string[];safe:boolean};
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
  if(!source)return null;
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
    return {container,branch,safe,selected:pick.selected,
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
  const write=scalar.has(input.kind);
  if(!write&&!gridStructure.has(input.kind))return;
  const name=input.sheetId??input.sheet;
  if(!name)return;
  const ws=ast.worksheets.get(name)??[...ast.worksheets.values()].find(s=>s.name===name);
  const part=ws?.partPath && ast.source.xmlParts.get(ws.partPath);
  if(!part)return;
  const match=locate(part);
  if(!match||match.safe)return;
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
