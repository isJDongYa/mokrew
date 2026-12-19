import { formulaProfile, measuredFunctions, measuredStorage, lexicalProfile } from '../spreadsheet/formulaProfile.js';
import type { DocumentTarget } from '@mokrew/contracts/document-engine';
import type { TargetDecision } from '@mokrew/document/native';
import { documentTarget } from '@mokrew/contracts/document-review';
import { sheetAddress, sheetSplitPanes, type SheetView, type sheetAxes } from '@mokrew/document/sheet-layout';

type Profile=Readonly<DocumentTarget>;
type Mode={ mode?:string; referenceMode?:string; calculationCompleted?:boolean; calculateOnSave?:boolean };
type Bounds={top:number;bottom:number;left:number;right:number};
type Axes=ReturnType<typeof sheetAxes>;

// A display warning can suggest a separate export. It must not supply a
// function result or override the document's calculation/reference settings.
export function workbookPolicy(target:Profile):readonly TargetDecision[] {
  return [
    {rule:'date-epoch',behavior:'workbook-date-system',basis:'document'},
    {rule:'calculation',behavior:'workbook-calculation-mode',basis:'document'},
    {rule:'grid',behavior:target.purpose==='print'?'print-bands':'worksheet-view',basis:'standard'},
    {rule:'references',behavior:'use-refMode-or-A1',basis:'document'},
    {rule:'result-cache',behavior:'respect-calcMode-and-pending-calculation',basis:'document'},
    measuredFunctions(target)
      ? {rule:'functions',behavior:formulaProfile,basis:'observed',evidence:'formula-corpus/F146,F183,E056-E060,E128-E130'}
      : measuredStorage(target)
        ? {rule:'functions',behavior:lexicalProfile,basis:'observed',evidence:'prefix/B1:D1,B3:E4;edge/P10:Q17'}
        : {rule:'functions',behavior:'standard',basis:'standard'},
  ];
}

function displayArea(axes:Axes,view:SheetView|undefined,bounds:Bounds) {
  const pane=view?.pane;
  const frozen=pane?.state?.startsWith('frozen');
  const origin=sheetAddress(pane?.topLeftCell??'');
  const row=frozen?Math.max(0,pane?.ySplit??0):0;
  const column=frozen?Math.max(0,pane?.xSplit??0):0;
  const split=sheetSplitPanes(view,axes);
  const windows=frozen
    ? (row?[0,1]:[0]).flatMap(y=>(column?[0,1]:[0]).map(x=>({
        name:y?(x?'bottomRight':'bottomLeft'):(x?'topRight':'topLeft'),
        row:row&&!y?1:origin?.row??row+1,column:column&&!x?1:origin?.column??column+1,
      })))
    : split.panes;
  const panes=windows.map(p=>({name:p.name,row:p.row,column:p.column,
    x:axes.columns.offset(p.column),y:axes.rows.offset(p.row)}));
  return {panes,active:panes.find(p=>p.name===pane?.activePane)?.name??panes[0]!.name,
    bounds:{...bounds,x:axes.columns.offset(bounds.left),y:axes.rows.offset(bounds.top),
      rightEdge:axes.columns.offset(bounds.right+1),bottomEdge:axes.rows.offset(bounds.bottom+1)}};
}

// Keep just the active window. Geometry depends on the resolved axes and
// environment, while values and formulas are always read from the live AST.
export class WorkbookDisplayWindow {
  private last?: {axes:Axes;key:string;area:ReturnType<typeof displayArea>};
  clear(){this.last=undefined}
  project(input:unknown,revision:readonly number[],axes:Axes,view:SheetView|undefined,bounds:Bounds,calc?:Mode) {
    if(input===undefined){this.clear();return}
    const target=documentTarget(input);
    if(target.purpose!=='display')throw new TypeError('网格读取需要显示目标');
    const key=JSON.stringify([target,revision,bounds]);
    const cached=this.last?.axes===axes && this.last.key===key;
    if(!cached)this.last={key,axes,area:displayArea(axes,view,bounds)};
    return {target,cacheHit:cached,position:structuredClone(this.last!.area),
      functions:measuredFunctions(target)?formulaProfile:measuredStorage(target)?lexicalProfile:'standard',
      references:calc?.referenceMode??'A1',calculation:calc?.mode??'auto',
      pending:calc?.calculationCompleted===false,calculateOnSave:calc?.calculateOnSave!==false};
  }
}
