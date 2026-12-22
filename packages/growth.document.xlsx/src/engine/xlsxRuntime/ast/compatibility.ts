import {worksheetBranchRisk} from './worksheetBranches.js';
import type {XlsxPackageSource} from './packageSource.js';
import {pivotRisks,type PivotWorkbook} from './pivotCompatibility.js';
import {analyzeFormulaCompatibility,formulaProfile} from '../spreadsheet/formulaCompatibility.js';
import {cellAt} from './gridIndex.js';
import {parseXlsxCellReference} from '../spreadsheet/cellReference.js';
import {calculateXlsxModel,formulaText} from '../spreadsheet/formulaCalculation.js';

type FormulaCell={reference:string;row:number;column:number;formula?:{kind:string;text:string;role?:string};formulaMembership?:unknown;
  metadata?:{richValue?:{type?:string;localImage?:{partPath:string;contentType:string;alt?:string}}};
  content?:{kind:string;code?:string;value?:unknown;index?:number}};
type Workbook={source?:XlsxPackageSource;workbook:PivotWorkbook&{definedNames:readonly {name:string;formula?:string}[];calculation?:{mode?:string}};
  sharedStrings:readonly {text?:string}[];worksheets:ReadonlyMap<string,{partPath?:string;cells:readonly FormulaCell[];opaqueSource?:unknown;
    reviewConversations?:readonly {reference?:string;messages:readonly {personId?:string}[]}[];
    protectedRanges?:readonly {securityDescriptors?:readonly string[]}[];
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
        return {scope,profile:formulaProfile,offset,items,scanned,incomplete,nextOffset:start+i,truncated:true,continuation:'cell-index'};
      const cell=sheet.cells[i]!;
      scanned++;
      const f=cell.formula;
      const rich=cell.metadata?.richValue;
      if (rich?.type==='_localImage') {
        const native=rich.localImage;
        const canReplace=!!native && !f && !cell.formulaMembership && !manual && !sheet.protection?.sheet &&
          cell.content?.code==='#VALUE!' && ['image/png','image/jpeg','image/gif'].includes(native.contentType);
        items.push({sheetId:id,cell:cell.reference,issues:[{name:'_localImage',risk:'cell-image-loss',severity:'critical'}],
          imageAction:canReplace?'convert-to-dispimg':'preserve-original'});
        continue;
      }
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
      const info=analyzeFormulaCompatibility(source,locale,names,ref=>{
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
    // A comment can be anchored to an empty cell with no <c>. Give each
    // conversation its own position in the scan, including across page breaks.
    const threads=sheet.reviewConversations??[];
    for(let i=Math.max(0,offset-start);i<threads.length;i++){
      signal?.throwIfAborted();
      if(scanned>=scanLimit||items.length>=limit)
        return {scope,profile:formulaProfile,offset,items,scanned,incomplete,nextOffset:start+i,truncated:true,continuation:'cell-index'};
      const thread=threads[i]!;
      scanned++;
      items.push({sheetId:id,cell:thread.reference??'',kind:'threadedComment',messages:thread.messages.length,
        issues:[{risk:'thread-loss',reason:'threaded-comments'}]});
    }
    start+=threads.length;
    const grid=worksheetBranchRisk(sheet.partPath?ast.source?.xmlParts.get(sheet.partPath):undefined,id,sheet.cells);
    if(grid){
      if(start>=offset){
        if(scanned>=scanLimit||items.length>=limit)
          return {scope,profile:formulaProfile,offset,items,scanned,incomplete,nextOffset:start,truncated:true,continuation:'cell-index'};
        items.push(grid);
        scanned++;
      }
      start++;
    }
  }
  for(const issue of pivotRisks(ast.workbook,sheetId,signal)){
    if(start<offset){start++;continue;}
    if(scanned>=scanLimit||items.length>=limit)
      return {scope,profile:formulaProfile,offset,items,scanned,incomplete,nextOffset:start,truncated:true,continuation:'cell-index'};
    items.push(issue);
    scanned++;
    start++;
  }
  return {scope,profile:formulaProfile,offset,items,scanned,incomplete,truncated:false};
}

// Called only for explicit report or compatible-copy export. Ordinary incremental
// saves and single-cell reads must not scan every row in a paged workbook.
export function planCompatibility(ast:Workbook,locale?:string,signal?:AbortSignal){
  const commands:{kind:'sheet.setCell';sheet:string;cell:string;value:null;formula:{kind:'normal';text:string}}[]=[];
  let offset=0,total=0,blocked=0,scanned=0,incomplete=false;
  const branches:BranchCheck[]=[];
  const images:{sheetId:string;cell:string}[]=[];
  let readsFormula=false,threadCount=0,messageCount=0;
  const affected=new Set<string>(),slicers=new Set<string>(),charts=new Set<string>();
  const pivotExamples:{sheetId:string;cell:string;field:string}[]=[];
  let timelineCount=0;
  const worksheetBranches:NonNullable<ReturnType<typeof worksheetBranchRisk>>[]=[];
  const threadExamples:{sheetId:string;cell:string}[]=[];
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
      if ('reports' in entry && entry.kind==='pivotTimeline'){
        blocked++;
        timelineCount++;
        for(const report of entry.reports)affected.add(report.id);
        for(const part of entry.slicers)slicers.add(part);
        for(const part of entry.charts)charts.add(part);
        if(pivotExamples.length<12)pivotExamples.push({sheetId:entry.sheetId,cell:entry.cell,field:entry.field});
      } else if (entry.kind==='threadedComment' && typeof entry.messages==='number') {
        blocked++;
        threadCount++;
        messageCount+=entry.messages;
        if(threadExamples.length<12)threadExamples.push({sheetId:entry.sheetId,cell:entry.cell});
      } else if ('canProject' in entry) {
        worksheetBranches.push(entry);
        if(!entry.canProject)blocked++;
      } else if ('imageAction' in entry) {
        if (entry.imageAction==='convert-to-dispimg' && images.length+commands.length<1000)
          images.push({sheetId:entry.sheetId,cell:entry.cell});
        else blocked++;
      } else if('proposal' in entry&&entry.proposal && commands.length<1000){
        planned.add(entry.sheetId+'!'+entry.cell);
        commands.push({kind:'sheet.setCell',sheet:entry.sheetId,cell:entry.cell,value:null,formula:{kind:'normal',text:entry.proposal}});
      }else if(risks.includes('formula-loss'))blocked++;
    }
    for(const c of checks)if(planned.has(c.sheetId+'!'+c.cell))branches.push(c);
    offset=page.nextOffset??-1;
  } while(offset>=0);
  const authors=new Set<string>();
  if(threadCount)for(const sheet of ast.worksheets.values())for(const thread of sheet.reviewConversations??[]){
    signal?.throwIfAborted();
    for(const message of thread.messages)if(message.personId)authors.add(message.personId.toUpperCase());
  }
  return {commands,images,branches,worksheetBranches,report:{profile:formulaProfile,total,scanned,blocked,incomplete,readsFormula,examples,
    ...(timelineCount>0 && {pivotLoss:{timelineCaches:timelineCount,reports:affected.size,
      slicers:slicers.size,charts:charts.size,examples:pivotExamples}}),
    ...(threadCount>0 && {threadLoss:{threads:threadCount,messages:messageCount,authors:authors.size,examples:threadExamples}}),
    ...(worksheetBranches.length && {worksheetOrigins:worksheetBranches.map(({sheetId,partPath,canProject,origins})=>
      ({sheetId,partPath,canProject,origins})),worksheetData:{sheets:worksheetBranches.length,
      cells:worksheetBranches.reduce((n,grid)=>n+grid.cellCount,0),
      protectedSheets:worksheetBranches.filter(grid=>ast.worksheets.get(grid.sheetId)?.protectedRanges?.some(
        range=>range.securityDescriptors?.length)).length,
      unsafe:worksheetBranches.filter(grid=>!grid.canProject).length}}),
    ...(images.length && {cellImages:images.length})}};
}

type Scalar={kind:string;value?:unknown;code?:string};
export function sameCopyResult(a?:Scalar,b?:Scalar) {
  if(!a || !b || a.kind!==b.kind || a.code!==b.code)return false;
  if(a.kind==='number'){
    const x=a.value,y=b.value;
    return typeof x==='number' && typeof y==='number' && Number.isFinite(x) && Number.isFinite(y)
      && x===y;
  }
  return ['boolean','text','formulaString','error','blank'].includes(a.kind) && a.value===b.value;
}

// IF deliberately skips inactive branches during normal calculation. Compare each
// rewritten subexpression in its original cell context, including nested IFs and
// predicates. A preview must not force a branch by editing a user's precedents.
export function* branchComparisons(ast:Workbook,branches:BranchCheck[],options:{signal?:AbortSignal}){
  if(!branches.length)return;
  const calculation=calculateXlsxModel(ast.workbook,ast.worksheets,ast.sharedStrings,{
    ...options,references:[],preserveUnavailable:true,skipDataTables:true,
  });
  for(const {sheetId,cell,source,replacement} of branches){
    options.signal?.throwIfAborted();
    let reason='unavailable',original:Scalar|undefined,variant:Scalar|undefined;
    try {
      const before=calculation.previewAt(sheetId,cell,source);
      const after=calculation.previewAt(sheetId,cell,replacement);
      if(!before.pending && !after.pending){
        original=before.value;variant=after.value;
        reason=sameCopyResult(original,variant)?'equal':'different';
      }
    } catch {
      options.signal?.throwIfAborted();
    }
    yield {sheetId,cell,reason,original,variant};
  }
}
export function checkPortableBranches(ast:Workbook,branches:BranchCheck[],options:{signal?:AbortSignal}){
  for(const {sheetId,cell,reason} of branchComparisons(ast,branches,options)){
    if(reason==='equal')continue;
    throw Object.assign(new Error('兼容副本的 '+sheetId+'!'+cell+' 条件分支无法确认等价，已保留原式。'),{
      code:'XLSX_UNSAFE_COMPATIBLE_COPY',sheetId,cell,reason,scope:'conditional-branch',
    });
  }
}

// The fallback of a native rich value can be an error whereas DISPIMG is
// text in expressions. Decline a copy that changes a dependent formula.
export function checkDisplayImageDependencies(original:Workbook, variant:Workbook,
    images:readonly {sheetId:string;cell:string}[],options:{signal?:AbortSignal}) {
  const references=images.map(({sheetId,cell})=>[sheetId,cell]);
  const changed=new Set(references.map(([id,cell])=>id+'!'+cell));
  const evaluate=(book:Workbook)=>calculateXlsxModel(book.workbook,book.worksheets,book.sharedStrings,
    {...options,references,snapshot:true,preserveUnavailable:true,skipDataTables:false});
  const before=evaluate(original),after=evaluate(variant);
  for (const key of new Set([...before.targets,...after.targets])) {
    if (changed.has(key))continue;
    if (before.unavailableDetails.has(key) || after.unavailableDetails.has(key) ||
        !sameCopyResult(before.results.get(key),after.results.get(key))) {
      throw Object.assign(new Error('图片转换会影响引用该单元格的公式'),{code:'XLSX_UNSAFE_COMPATIBLE_COPY',dependency:key});
    }
  }
}

// A replacement can preserve the scalar shown in its own cell while changing a
// downstream IF, a spill boundary, or the literal observed by FORMULATEXT.
// Run independent graphs. Only a confirmed text observer may change a value.
export function verifyFormulaProjection(before:Workbook,after:Workbook,plan:ReturnType<typeof planCompatibility>,
    allowText:boolean,options:{signal?:AbortSignal}){
  const evaluate=(book:Workbook)=>calculateXlsxModel(book.workbook,book.worksheets,book.sharedStrings,
    {...options,snapshot:true,preserveUnavailable:true,skipDataTables:false});
  const a=evaluate(before),b=evaluate(after);
  const references=plan.commands.map(c=>[c.sheet,c.cell]);
  const roots=new Set(references.map(([id,ref])=>id+'!'+ref));
  const pending=new Set<string>([...roots,...a.affectedBy(references),...b.affectedBy(references)]);
  const risks:{key:string;reason:string}[]=[];
  const fail=(key:string,reason:string):never=>{
    throw Object.assign(new Error('兼容公式无法安全替换，已保留原工作簿。'),{
      code:'XLSX_UNSAFE_COMPATIBLE_COPY',scope:'dependency',key,reason});
  };
  const observers=new Set<string>();
  if(allowText&&plan.report.readsFormula)for(const key of pending){
    const split=key.lastIndexOf('!'),id=key.slice(0,split),address=key.slice(split+1);
    const sheet=before.worksheets.get(id);
    const cell=sheet&&cellAt(sheet.cells,parseXlsxCellReference(address));
    if(cell?.formula&&/\bFORMULATEXT\s*\(/iu.test(formulaText(cell)??cell.formula.text))observers.add(key);
  }
  if(observers.size){
    const starts=[...observers].map(key=>key.split('!'));
    for(const key of [...a.affectedBy(starts),...b.affectedBy(starts)])observers.add(key);
  }
  for(const key of pending){
    options.signal?.throwIfAborted();
    if(a.unavailableDetails.has(key)||b.unavailableDetails.has(key))fail(key,'unavailable');
    const first=a.results.get(key),second=b.results.get(key);
    const shape=(result:typeof a)=>JSON.stringify([result.dynamicRanges.get(key),result.spillBlockers.get(key),
      result.spillSources.get(key),result.arrayFollowers.has(key)]);
    if(shape(a)!==shape(b))fail(key,'different-shape');
    // Structured rewrites may explicitly add references to the endpoints of a
    // range. Compare the actual bound addresses, not token or section counts.
    const edges=(result:typeof a)=>[...result.graph.get(key)??[]].sort();
    if(JSON.stringify(edges(a))!==JSON.stringify(edges(b)))fail(key,'different-binding');
    if(sameCopyResult(first,second))continue;
    if(!roots.has(key)&&observers.has(key)){
      risks.push({key,reason:'formula-text'});
      continue;
    }
    fail(key,'different-value');
  }
  return {checked:pending.size,changes:risks,precision:'exact'};
}
