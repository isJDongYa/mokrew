import {analyzeWpsFormula,wpsProfile} from '../spreadsheet/wpsCompatibility.js';
import {cellAt} from './gridIndex.js';
import {parseXlsxCellReference} from '../spreadsheet/cellReference.js';
import {formulaText} from '../spreadsheet/formulaCalculation.js';

type FormulaCell={reference:string;row:number;column:number;formula?:{kind:string;text:string;role?:string};formulaMembership?:unknown;
  metadata?:unknown;content?:{kind:string;value?:unknown;index?:number}};
type Workbook={workbook:{definedNames:readonly {name:string;formula?:string}[];calculation?:{mode?:string}};
  sharedStrings:readonly {text?:string}[];worksheets:ReadonlyMap<string,{cells:readonly FormulaCell[];opaqueSource?:unknown;
    protection?:{sheet?:boolean};cellPresentations?:ReadonlyMap<string,{resolvedStyle?:{protection?:{hidden?:boolean}}}>}>};
type Query={scope:string;offset?:number;limit?:number;scanLimit?:number;sheetId?:string};
export function compatibilityPage(ast:Workbook,query:Query,locale?:string,signal?:AbortSignal){
  const {scope,offset=0,limit=32,scanLimit=16384,sheetId,...other}=query;
  if(Object.keys(other).length||![offset,limit,scanLimit].every(Number.isSafeInteger)||offset<0||limit<1||limit>100||
    scanLimit<1||scanLimit>16384||sheetId!==undefined&&!ast.worksheets.has(sheetId))throw new TypeError('Invalid XLSX compatibility query');
  const names=new Set(ast.workbook.definedNames.map(n=>n.name.toUpperCase()));
  const items=[];
  let scanned=0,start=0,incomplete=false;
  const manual=ast.workbook.calculation?.mode==='manual';
  for(const [id,sheet] of ast.worksheets){
    if(sheetId!==undefined&&sheetId!==id)continue;
    if(sheet.opaqueSource){incomplete=true;continue;}
    for(let i=Math.max(0,offset-start);i<sheet.cells.length;i++){
      if((scanned&255)===0)signal?.throwIfAborted();
      if(scanned>=scanLimit||items.length>=limit)
        return {scope,profile:wpsProfile,offset,items,scanned,incomplete,nextOffset:start+i,truncated:true,continuation:'cell-index'};
      const cell=sheet.cells[i]!;
      scanned++;
      const f=cell.formula;
      if(!f){
        const content=cell.content;
        const text=content?.kind==='sharedString'?ast.sharedStrings[content.index!]?.text:
          (content?.value as {text?:string}|undefined)?.text;
        if(typeof text==='string'&&/^=(?:_xlfn\.)?RANK\.(?:AVG|EQ)\(/iu.test(text))
          items.push({sheetId:id,cell:cell.reference,issues:[{name:'RANK',risk:'formula-like-text',severity:'critical'}]});
        continue;
      }
      const hidden=(ref:string)=>sheet.protection?.sheet && sheet.cellPresentations?.get(ref)?.resolvedStyle?.protection?.hidden;
      if(hidden(cell.reference)){incomplete=true;continue;}
      const source=formulaText(cell)??f.text;
      const info=analyzeWpsFormula(source,locale,names,ref=>{
        const target=cellAt(sheet.cells,parseXlsxCellReference(ref));
        if(hidden(ref) || !target?.formula || target.formula.role==='follower')return;
        return target.formula.text;
      });
      if(!info.issues.length&&!info.unparsed)continue;
      const editable=!manual&&f.kind==='normal'&&!f.role&&!cell.formulaMembership&&!cell.metadata;
      items.push({sheetId:id,cell:cell.reference,source,kind:f.kind,issues:info.issues,unparsed:info.unparsed,
        ...(editable&&info.proposal?{proposal:info.proposal}:{})});
    }
    start+=sheet.cells.length;
  }
  return {scope,profile:wpsProfile,offset,items,scanned,incomplete,truncated:false};
}

// Called only for explicit report or WPS-copy export. Ordinary incremental
// saves and single-cell reads must not scan every row in a paged workbook.
export function planCompatibility(ast:Workbook,locale?:string,signal?:AbortSignal){
  const commands:{kind:'sheet.setCell';sheet:string;cell:string;value:null;formula:{kind:'normal';text:string}}[]=[];
  let offset=0,total=0,blocked=0,scanned=0,incomplete=false;
  let readsFormula=false;
  const examples:{sheetId:string;cell:string;risks:string[]}[]=[];
  do {
    const page=compatibilityPage(ast,{scope:'compatibility',offset,limit:100},locale,signal);
    scanned+=page.scanned;
    incomplete||=page.incomplete;
    for(const entry of page.items){
      total++;
      const risks=entry.issues.map(issue=>issue.risk);
      readsFormula ||= risks.includes('formula-spelling') || !!('unparsed' in entry && entry.unparsed);
      if(examples.length<32)examples.push({sheetId:entry.sheetId,cell:entry.cell,risks});
      if('proposal' in entry&&entry.proposal && commands.length<1000)
        commands.push({kind:'sheet.setCell',sheet:entry.sheetId,cell:entry.cell,value:null,formula:{kind:'normal',text:entry.proposal}});
      else if(risks.includes('formula-loss'))blocked++;
    }
    offset=page.nextOffset??-1;
  } while(offset>=0);
  return {commands,report:{profile:wpsProfile,total,scanned,blocked,incomplete,readsFormula,examples}};
}
