import { calculateXlsxModel } from './formulaCalculation.js';
import type { XlsxFormulaEnvironment } from './formulaInformation.js';

interface SnapshotSource {
  workbook?: unknown;
  worksheets: ReadonlyMap<string,unknown>;
  sharedStrings?: readonly unknown[];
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
const snapshots = new WeakMap<SnapshotSource,Result>();

// Asts are immutable. One read-only evaluation serves the grid, audit, inventory and wizard.
export function formulaSnapshot(ast:SnapshotSource, formulaEnvironment?:XlsxFormulaEnvironment):Result {
  let snapshot = snapshots.get(ast);
  if (!snapshot) {
    snapshot = calculateXlsxModel(ast.workbook,ast.worksheets,ast.sharedStrings ?? [],{
      skipDataTables:true,preserveUnavailable:true,snapshot:true,formulaEnvironment,
    });
    snapshots.set(ast,snapshot);
  }
  return snapshot;
}

export function formulaIssue(snapshot:Result, key:string, sheets:ReadonlyMap<string,{name?:string}>):FormulaIssue|undefined {
  const detail = snapshot.unavailableDetails.get(key) as Reason|undefined;
  if (!detail) return;
  function label(address:string) {
    const split=address.lastIndexOf('!');
    const sheet=address.slice(0,split);
    return (sheets.get(sheet)?.name ?? sheet)+address.slice(split);
  }
  const value=snapshot.results.get(key);
  return {state:!value || value.kind==='blank' ? 'pending':'cached',name:detail.name ?? detail.code,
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
  const evaluate = (expression:string) => {
    try {
      const {value,pending} = snapshot.previewAt(sheet,cell,expression) as {value:Value; pending?:Reason};
      if (pending) return {pending:pending.name ?? pending.code,volatile:pending.volatile===true};
      return {value:display(value),error:value.code};
    } catch (failure) {
      return {invalid:true, message:failure instanceof Error?failure.message:String(failure)};
    }
  };
  return {args:args.map(arg=>arg.trim()?evaluate(arg):{}),result:evaluate(formula)};
}
