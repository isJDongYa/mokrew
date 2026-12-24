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
import { isList } from './array.js';
import { formulaRestricted } from '../ast/protectionView.js';
import { calculateXlsxModel } from './formulaCalculation.js';
import type { XlsxFormulaEnvironment } from './formulaInformation.js';

// calcCompleted covers the whole file. After an explicit local pass, an
// unavailable external formula must not mark unrelated results as stale.
// This marker is session state. Reopened files with calcCompleted=0 are
// treated conservatively until another explicit pass.
export function manualCalculationPending(ast:object, calculation?:{mode?:string;calculationCompleted?:boolean}, sheetId?:string) {
  if (calculation?.mode !== 'manual' || calculation.calculationCompleted !== false) return false;
  if ('localManualPass' in ast && ast.localManualPass === true) return false;
  return !(sheetId && 'localManualSheets' in ast && isList(ast.localManualSheets) && ast.localManualSheets.includes(sheetId));
}

interface SnapshotSource {
  workbook: import('./calculationTypes.js').CalendarWorkbook;
  worksheets: ReadonlyMap<string,import('./calculationTypes.js').CalculationSheet>;
  sharedStrings?: import('./calculationTypes.js').StringTable;
}

export type FormulaIssue = {
  state:'cached'|'pending';
  name:string;
  code:string;
  source:string;
  dependency?:string;
};
type Reason = {code:string; name?:string; source?:string; dependency?:string; volatile?:boolean};
type Result = ReturnType<typeof calculateXlsxModel>;
// The same immutable workbook can be evaluated under different local contexts.
export function formulaContextKey(environment?: XlsxFormulaEnvironment) {
  return JSON.stringify([environment?.documentPath, environment?.locale, environment?.release, environment?.openWorksheetCount?.(),
    environment?.externalVersion,environment?.clockVersion,environment?.randomVersion]);
}
const snapshots = new WeakMap<SnapshotSource,{key:string; result:Result; rtd?:XlsxFormulaEnvironment['rtd']}>();

// Asts are immutable. One read-only evaluation serves the grid, audit, inventory and wizard.
export function formulaSnapshot(ast:SnapshotSource, formulaEnvironment?:XlsxFormulaEnvironment):Result {
  const key = formulaContextKey(formulaEnvironment);
  const cached = snapshots.get(ast);
  if (cached && cached.key === key && cached.rtd === formulaEnvironment?.rtd) return cached.result;
  const result = calculateXlsxModel(ast.workbook,ast.worksheets,ast.sharedStrings ?? [],{
    skipDataTables:true,preserveUnavailable:true,snapshot:true,formulaEnvironment,
  });
  snapshots.set(ast,{key,result,rtd:formulaEnvironment?.rtd});
  return result;
}

export function formulaIssue(snapshot:Result, key:string, sheets:ReadonlyMap<string,{name?:string}>):FormulaIssue|undefined {
  const detail = snapshot.unavailableDetails.get(key);
  if (!detail) return;
  function label(address:string) {
    const split=address.lastIndexOf('!');
    const sheet=address.slice(0,split);
    return (sheets.get(sheet)?.name ?? sheet)+address.slice(split);
  }
  const value=snapshot.results.get(key);
  const restricted=[key,detail.source,detail.dependency].some(address=>{
    if(!address)return false;
    const at=address.lastIndexOf('!');
    return formulaRestricted(sheets.get(address.slice(0,at)) as Parameters<typeof formulaRestricted>[0],address.slice(at+1));
  });
  return {state:!value || value.kind==='blank' ? 'pending':'cached',name:restricted?detail.code:detail.name ?? detail.code,
    code:detail.code,source:label(detail.source ?? key),...(detail.dependency?{dependency:label(detail.dependency)}:{})};
}

type Value = {kind:string;value?:unknown;code?:string;rows?:Value[][];values?:Value[]};
function display(value:Value):string {
  if (value.kind==='array' || value.kind==='sparse') {
    const rows = value.rows ?? [value.values ?? []];
    const lines = rows.slice(0,6).map(row=>row.slice(0,5).map(v=>display(v).slice(0,48)).join(', ')+(row.length>5?' …':''));
    return '{'+lines.join(' ; ')+(rows.length>6 || value.kind==='sparse'?' …':'')+'}';
  }
  if (value.kind==='boolean') return value.value?'TRUE':'FALSE';
  if (value.kind==='text') return '"'+String(value.value).replaceAll('"','""').slice(0,256)+'"';
  return String(value.code ?? value.value ?? '').slice(0,256);
}

// Never create a trial transaction. Arguments are evaluated against the committed snapshot.
export function previewFormula(snapshot:Result, sheet:string, cell:string, formula:string, args:string[]) {
  const evaluate = (expression:string,asCell=false) => {
    try {
      const {value,pending} = snapshot.previewAt(sheet,cell,expression,asCell) as {value:Value; pending?:Reason};
      if (pending) return {pending:pending.name ?? pending.code,volatile:pending.volatile===true};
      return {value:display(value),error:value.code};
    } catch (failure) {
      return {invalid:true, message:failure instanceof Error?failure.message:String(failure)};
    }
  };
  return {args:args.map(arg=>arg.trim()?evaluate(arg):{}),result:evaluate(formula,true)};
}
