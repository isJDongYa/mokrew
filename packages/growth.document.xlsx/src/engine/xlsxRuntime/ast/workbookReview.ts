import type {CompatibilityIssue,TargetDecision} from '@mokrew/contracts/document-engine';
import type {ReviewContext,ReviewResult} from '@mokrew/document/native';
import {parseXlsxCellRangeReference,parseXlsxCellReference} from '../spreadsheet/cellReference.js';
import {parseXlsxFormula,visitXlsxFormula} from '../spreadsheet/formulaLanguage.js';
import {formulaText} from '../spreadsheet/formulaCalculation.js';
import {calculateTrial} from '../spreadsheet/calculationTrial.js';
import {measuredFunctions,measuredStorage,observedCall,functionIdentity} from '../spreadsheet/formulaProfile.js';
import {analyzeFormulaCompatibility} from '../spreadsheet/formulaCompatibility.js';
import {manualCalculationPending} from '../spreadsheet/formulaSnapshot.js';
import {branchSummary} from './worksheetBranches.js';
import {pivotRisks} from './pivotCompatibility.js';
import {planCompatibility,branchComparisons} from './compatibility.js';
import {formattedXlsxValue,scalarValue} from './cellDisplay.js';
import {cellOffset} from './gridIndex.js';
import type {Cell,Worksheet,XlsxReadAst} from './agentView.js';
import type {XlsxPackageSource} from './packageSource.js';

type Root=XlsxReadAst & {source:XlsxPackageSource};
type CopyPlan=ReturnType<typeof planCompatibility>;
type Context={
  generation:number;epoch:number;environmentRevision:number;providerRevision:number;
  encrypted:boolean;device:boolean;locale?:string;changed:ReadonlySet<string>;
  valid:()=>boolean;compile:(plan:CopyPlan,signal?:AbortSignal)=>Uint8Array;
};
type Range=ReturnType<typeof parseXlsxCellRangeReference>;

function scope(ast:Root,object?:string){
  if(!object || object==='workbook')return {};
  const [id,address,...extra]=object.replace(/^xlsx:cell:(workbook:sheet:\d+):/u,'$1!').replace(/:cell:/u,'!').split('!');
  if(!id||!ast.worksheets.has(id)||extra.length||address==='')throw new TypeError('请指定本工作簿的工作表标识与单元格范围。');
  return {id,range:address?parseXlsxCellRangeReference(address.replaceAll('$','')):undefined};
}
function* selectedCells(sheet:Worksheet,range?:Range):Generator<Cell>{
  if(!range){yield* sheet.cells;return}
  const {start,end}=range;
  for(let i=cellOffset(sheet.cells,start);i<sheet.cells.length;i++){
    const cell=sheet.cells[i]!;
    if(cell.row>end.row)return;
    if(cell.column>=start.column&&cell.column<=end.column)yield cell;
  }
}
function contains(range:Range|undefined,address:string) {
  if(!range)return true;
  const {row,column}=parseXlsxCellReference(address);
  return row>=range.start.row&&row<=range.end.row&&column>=range.start.column&&column<=range.end.column;
}

// This guard is shared by incremental/full compilation, save-as relocation and
// ordinary saves. A damaged, untouched part may still be preserved verbatim.
export function saveProblems(ast:Root,changed:ReadonlySet<string>,rewrite=false) {
  const issues:CompatibilityIssue[]=[];
  const block=(code:string,object:string)=>issues.push({code,object,effect:'blocked'});
  if(changed.size||rewrite){
    for(const path of ast.source.signatureParts)block('signature-coverage',path);
    if(!ast.source.signatureParts.length)for(const link of ast.source.relationships)
      if(link.type.endsWith('/digital-signature/origin')&&link.mode==='Internal')
        block('signature-coverage',link.target);
  }
  for(const sheet of ast.workbook.sheets){
    const model=ast.worksheets.get(sheet.id);
    if(!model||!changed.has(sheet.partPath))continue;
    if(model.opaqueSource){block('unreadable-sheet',sheet.id);continue}
    const grid=branchSummary(ast.source.xmlParts.get(sheet.partPath));
    if(grid?.unavailable||grid?.competing&&!grid.sameAddresses)block('ambiguous-sheet-data',sheet.id);
  }
  for(const link of ast.source.diagnostics)
    if(changed.has(link.part) && link.issue)block('invalid-relationship',link.part+'#'+link.id);
  return issues;
}
export function checkWorkbookSave(ast:Root,changed:ReadonlySet<string>,rewrite=false) {
  const issues=saveProblems(ast,changed,rewrite);
  if(!issues.length)return;
  const signed=issues.some(item=>item.code==='signature-coverage');
  throw Object.assign(new Error(signed?'Remove digital signatures before rewriting this XLSX':
    '工作簿包含无法安全改写的数据分支或关系。请保留原件。'),{code:signed?'XLSX_SIGNED':'XLSX_UNSAFE_SAVE',issues});
}

function copyChanges(plan:CopyPlan){
  return [
    ...plan.commands.map(c=>'formula:'+c.sheet+'!'+c.cell),
    ...plan.images.map(c=>'cell-image:'+c.sheetId+'!'+c.cell),
    ...plan.worksheetBranches.map(c=>'sheet-data:'+c.sheetId),
    ...(plan.commands.length && plan.report.readsFormula?['formula-text:dependents']:[]),
  ];
}
export function reviewWorkbook(ast:Root,request:ReviewContext,context:Context):ReviewResult{
  const {target,stage,object,signal}=request;
  const {id,range}=scope(ast,object);
  const copy=stage==='copy';
  const legacy=!!target&&measuredFunctions(target);
  const storage=!!target&&measuredStorage(target);
  const calc=ast.workbook.calculation;
  const checked:string[]=[],unchecked:string[]=[],issues:CompatibilityIssue[]=[];
  const decisions:TargetDecision[]=[...request.decisions];
  const decisionKeys=new Set<string>();
  const trial:{sheetId:string;cell:string}[]=[];
  let trimmed=false;
  const reported=new Set<string>();
  const issue=(code:string,object:string,effect:CompatibilityIssue['effect'])=>{
    const key=JSON.stringify([code,object,effect]);
    if(reported.has(key))return;
    if(issues.length>=4000||object.length>512){trimmed=true;return}
    reported.add(key);
    issues.push({code,object,effect});
  };
  const decision=(rule:string,behavior:string,basis:TargetDecision['basis'],evidence?:string)=>{
    const key=JSON.stringify([rule,behavior]);
    if(decisionKeys.has(key))return;
    if(decisions.length>=1024 || behavior.length>512){trimmed=true;return}
    decisionKeys.add(key);decisions.push({rule,behavior,basis,...(evidence&&{evidence})});
  };
  const cover=(list:string[],entry:string)=>{
    if(list.length<4000&&entry.length<=512)list.push(entry);
    else trimmed=true;
  };
  const environment=JSON.stringify({date:ast.workbook.properties.dateSystem,mode:calc?.mode??'auto',
    pending:manualCalculationPending(ast,calc),epoch:context.epoch,generation:context.generation,
    provider:context.providerRevision,environment:context.environmentRevision,
    engineLocale:context.locale??'default',trialLocale:stage==='calculate'?target?.language:undefined,
    displayLocale:Intl.DateTimeFormat().resolvedOptions().locale,
    device:context.device?'measured':'unavailable',purpose:target?.purpose??'local'});
  decision('source-family',ast.source.family,'document');
  decision('date-system',String(ast.workbook.properties.dateSystem),'document');
  decision('calculation-mode',calc?.mode??'auto','document');
  if(target&&!legacy&&!storage)issue('unverified-environment','workbook','unknown');
  if(['display','print'].includes(stage)&&!context.device)cover(unchecked,'device-measurements');
  if(copy && !legacy)issue('copy-profile-unverified','workbook','unknown');
  for(const item of saveProblems(ast,context.changed,copy))issue(item.code,item.object,item.effect);
  if(copy&&context.encrypted)issue('encrypted-source','workbook','blocked');
  if(copy&&ast.source.identity!=='xlsx')issue('copy-format','workbook','blocked');
  if(!id)cover(checked,'workbook');
  for(const owner of ast.workbook.sheets){
    signal?.throwIfAborted();
    const key=owner.id;
    if(id&&id!==key){cover(unchecked,key);continue}
    const sheet=ast.worksheets.get(key);
    if(!sheet){cover(unchecked,key);continue}
    const grid=branchSummary(ast.source.xmlParts.get(owner.partPath));
    if(sheet.opaqueSource){
      cover(unchecked,key);
      issue(grid?.unavailable?'capability-gated':'unreadable-sheet',key,copy?'blocked':'unknown');
      continue;
    }
    cover(checked,range?key+'!'+range.reference:key);
    if(range)cover(unchecked,key+'!outside('+range.reference+')');
    if(sheet.protection?.sheet)issue('sheet-protected',key,'preserve');
    if(grid){
      const simple=grid.canProject&&grid.selected===0&&grid.candidates.length===2&&grid.candidates[1]?.branch==='fallback'&&
        grid.candidates[1].count===0&&grid.requires.length===1&&
        ['http://schemas.openxmlformats.org/spreadsheetml/2006/main','http://purl.oclc.org/ooxml/spreadsheetml/main'].includes(grid.requires[0]!);
      if(simple&&(legacy||storage))decision('sheetData:'+key,legacy?'may-read-empty':'choice:0','observed','worksheet-branches/strict,transitional');
      issue('source-branch:'+String(grid.selected),key,'preserve');
      if(!grid.canProject&&copy)issue('unsafe-projection',key,'blocked');
      if(grid.competing){
        for(const diff of grid.differences)if(contains(range,diff.cell))issue('branch-'+diff.reason,key+'!'+diff.cell,'unknown');
        if(grid.differenceCount>grid.differences.length)cover(unchecked,key+'!branch-differences');
      }
      if(grid.canProject&&legacy&&sheet.protectedRanges?.some(r=>r.securityDescriptors?.length))
        issue('protected-range-descriptors',key,'loss');
      for(const cell of selectedCells(sheet,range)){
        const position=key+'!'+cell.reference;
        if(simple&&legacy)issue('recipient-may-read-empty',position,'loss');
        else if(simple&&storage)issue('recipient-reads-choice',position,'preserve');
        else if(target)issue('unverified-branch',position,'unknown');
      }
    }
    for(const thread of sheet.reviewConversations??[]){
      if(contains(range,thread.reference))issue('threaded-comment',key+'!'+thread.reference,legacy?copy?'blocked':'loss':'preserve');
    }
    let count=0;
    for(const cell of selectedCells(sheet,range)){
      if((count++&255)===0)signal?.throwIfAborted();
      const position=key+'!'+cell.reference;
      if(sheet.protection?.sheet&&sheet.cellPresentations?.get(cell.reference)?.resolvedStyle?.protection?.hidden){
        if(cell.formula)issue('protected-formula',position,copy?'blocked':'preserve');
        continue;
      }
      if((stage==='print'||stage==='display')&&range){
        const value=scalarValue(cell,ast.sharedStrings);
        decision(stage+':'+position,JSON.stringify({kind:cell.content?.kind??'blank',value,
          text:formattedXlsxValue(ast,sheet,cell,value)}),'local');
      }
      if(cell.metadata?.richValue?.type==='_localImage')issue('local-cell-image',position,legacy?'loss':'preserve');
      if(cell.displayImage)issue('formula-cell-image',position,cell.displayImage.issue?'unknown':'preserve');
      if(stage==='calculate'&&target){
        if(trial.length<1024)trial.push({sheetId:key,cell:cell.reference});
        else if(trial.length===1024){cover(unchecked,key+'!remaining-calculation');trial.push({sheetId:key,cell:cell.reference})}
      }
      if(!cell.formula || !target || (!storage&&!legacy))continue;
      const source=formulaText(cell)??cell.formula.text;
      if(legacy)for(const risk of analyzeFormulaCompatibility(source,target.language).issues)
        issue(risk.risk,position,risk.severity==='info'?'preserve':'loss');
      if(!/(?:TEXTBEFORE|LEFT|BETAINV|BETA\.INV|AGGREGATE|_xludf\.)/iu.test(source))continue;
      try{
        visitXlsxFormula(parseXlsxFormula(source),(call:Parameters<typeof observedCall>[0]&{kind:string})=>{
          if(call.kind!=='call')return true;
          const info=observedCall(call,target);
          const {name,namespace}=functionIdentity(call);
          if(info){
            decision('function:'+namespace+name+':'+info.evidence+(name.includes('BETA')?':'+String(call.arguments?.[0]?.value):''),info.behavior,'observed',info.evidence);
            if(info.behavior==='unknown-name')issue('unrecognized-name',position,'loss');
            else if(info.behavior!=='evaluate')issue(info.behavior,position,'loss');
          }else if(namespace==='_xludf.')issue('unverified-user-function',position,'unknown');
          return true;
        });
      }catch{issue('unparsed-expression',position,'unknown')}
    }
  }
  for(const risk of pivotRisks(ast.workbook,id,signal)){
    if(!range||risk.cell&&contains(range,risk.cell))
      issue('timeline-cache',risk.sheetId+(risk.cell?'!'+risk.cell:''),legacy?copy?'blocked':'loss':'preserve');
  }
  if(target&&trial.length){
    const result=calculateTrial(ast,{target,cells:trial.slice(0,1024)},signal);
    for(const cell of result.cells){
      const label=cell.sheetId+'!'+cell.cell;
      const description=JSON.stringify({source:cell.source,kind:cell.kind,value:cell.value,code:cell.code});
      decision('trial:'+label,description,'local');
      if(cell.code)issue('trial-unavailable',label,'unknown');
    }
  }
  let candidate:ReviewResult['copy'];
  if(copy&&legacy&&!id&&!trimmed){
    const plan=planCompatibility(ast,target!.language,signal);
    if(plan.report.blocked||plan.report.incomplete)issue('incomplete-copy','workbook','blocked');
    // Compare unchosen arms without changing the live IF condition. Publish
    // type/code only so a branch probe cannot reveal a protected input.
    let index=0;
    if(!plan.report.incomplete)for(const item of branchComparisons(ast,plan.branches,{signal})){
      const position=item.sheetId+'!'+item.cell;
      const describe=(value:typeof item.original)=>value&&({kind:value.kind,code:value.code});
      decision('branch:'+position+':'+(++index),JSON.stringify({comparison:item.reason,precision:'exact',
        original:describe(item.original),variant:describe(item.variant)}),'local');
      if(item.reason!=='equal')issue('branch-'+item.reason,position,'blocked');
    }
    const changes=copyChanges(plan);
    if(changes.length>4000)cover(unchecked,'copy-change-limit');
    else{
      for(const change of changes)issue('proposed',change,'change');
      candidate={changes,valid:context.valid,compile:signal=>context.compile(plan,signal)};
    }
  }
  if(trimmed)unchecked.push('report-limit');
  const blocked=issues.some(i=>i.effect==='blocked');
  return {local:blocked?'blocked':unchecked.length?'unknown':'allowed',recipient:issues.some(i=>i.effect==='loss')?'risk':'unknown',
    checked,unchecked,issues,environment,decisions,...(candidate&&{copy:candidate})};
}
