import {analyzeWpsFormula,wpsProfile} from '../spreadsheet/wpsCompatibility.js';
import {cellAt} from './gridIndex.js';
import {parseXlsxCellReference} from '../spreadsheet/cellReference.js';
import {calculateXlsxModel,formulaText} from '../spreadsheet/formulaCalculation.js';

type FormulaCell={reference:string;row:number;column:number;formula?:{kind:string;text:string;role?:string};formulaMembership?:unknown;
  metadata?:unknown;content?:{kind:string;value?:unknown;index?:number}};
type Workbook={workbook:{definedNames:readonly {name:string;formula?:string}[];calculation?:{mode?:string}};
  sharedStrings:readonly {text?:string}[];worksheets:ReadonlyMap<string,{cells:readonly FormulaCell[];opaqueSource?:unknown;
    protection?:{sheet?:boolean};cellPresentations?:ReadonlyMap<string,{resolvedStyle?:{protection?:{hidden?:boolean}}}>}>};
type Query={scope:string;offset?:number;limit?:number;scanLimit?:number;sheetId?:string};
type BranchCheck={sheetId:string;cell:string;source:string;replacement:string};
export function compatibilityPage(ast:Workbook,query:Query,locale?:string,signal?:AbortSignal,checks?:BranchCheck[]){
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
      if(editable && info.proposal && info.branches && checks){
        for(const branch of info.branches)checks.push({sheetId:id,cell:cell.reference,...branch});
      }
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
  const branches:BranchCheck[]=[];
  let readsFormula=false;
  const examples:{sheetId:string;cell:string;risks:string[]}[]=[];
  do {
    const checks:BranchCheck[]=[];
    const page=compatibilityPage(ast,{scope:'compatibility',offset,limit:100},locale,signal,checks);
    const planned=new Set<string>();
    scanned+=page.scanned;
    incomplete||=page.incomplete;
    for(const entry of page.items){
      total++;
      const risks=entry.issues.map(issue=>issue.risk);
      readsFormula ||= risks.includes('formula-spelling') || !!('unparsed' in entry && entry.unparsed);
      if(examples.length<32)examples.push({sheetId:entry.sheetId,cell:entry.cell,risks});
      if('proposal' in entry&&entry.proposal && commands.length<1000){
        planned.add(entry.sheetId+'!'+entry.cell);
        commands.push({kind:'sheet.setCell',sheet:entry.sheetId,cell:entry.cell,value:null,formula:{kind:'normal',text:entry.proposal}});
      }else if(risks.includes('formula-loss'))blocked++;
    }
    for(const c of checks)if(planned.has(c.sheetId+'!'+c.cell))branches.push(c);
    offset=page.nextOffset??-1;
  } while(offset>=0);
  return {commands,branches,report:{profile:wpsProfile,total,scanned,blocked,incomplete,readsFormula,examples}};
}

type Scalar={kind:string;value?:unknown;code?:string};
export function sameCopyResult(a?:Scalar,b?:Scalar) {
  if(!a || !b || a.kind!==b.kind || a.code!==b.code)return false;
  if(a.kind==='number'){
    const x=a.value,y=b.value;
    return typeof x==='number' && typeof y==='number' && Number.isFinite(x) && Number.isFinite(y)
      && (x===y || x!==0 && Math.abs((y-x)/x)<1e-12);
  }
  return ['boolean','text','formulaString','error','blank'].includes(a.kind) && a.value===b.value;
}

// IF deliberately skips inactive branches during normal calculation. Compare each
// rewritten subexpression in its original cell context, including nested IFs and
// predicates. A preview must not force a branch by editing a user's precedents.
export function checkWpsBranches(ast:Workbook,branches:BranchCheck[],options:{signal?:AbortSignal}){
  if(!branches.length)return;
  const calculation=calculateXlsxModel(ast.workbook,ast.worksheets,ast.sharedStrings,{
    ...options,references:[],preserveUnavailable:true,skipDataTables:true,
  });
  for(const {sheetId,cell,source,replacement} of branches){
    options.signal?.throwIfAborted();
    let reason='unavailable';
    try {
      const before=calculation.previewAt(sheetId,cell,source);
      const after=calculation.previewAt(sheetId,cell,replacement);
      if(!before.pending && !after.pending){
        if(sameCopyResult(before.value,after.value))continue;
        reason='different';
      }
    } catch {
      options.signal?.throwIfAborted();
    }
    throw Object.assign(new Error('兼容副本的 '+sheetId+'!'+cell+' 条件分支无法确认等价，已保留原式。'),{
      code:'XLSX_WPS_UNSAFE_COPY',sheetId,cell,reason,scope:'conditional-branch',
    });
  }
}
