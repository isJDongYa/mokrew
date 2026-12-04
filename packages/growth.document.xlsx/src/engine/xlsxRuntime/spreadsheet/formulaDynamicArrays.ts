type Scalar = { kind: 'blank' } | { kind:'error'; code:string } | { kind:'number'; value:number }
  | { kind:'boolean'; value:boolean } | { kind:'text'; value:string };
type Value = Scalar | { kind:'array'; rows:Scalar[][] };
type Values = {
  number: (value:number) => Scalar;
  error: (code:string) => Scalar;
  array: (rows:Scalar[][]) => Value;
  numeric: (value:Scalar) => number | undefined;
  boolean: (value:Scalar) => boolean;
  maximumCells: number;
};

const arities: Record<string, readonly [number,number]> = { FILTER:[2,3], SEQUENCE:[1,4], SORT:[1,4], UNIQUE:[1,3] };
export const dynamicXlsxFunctions = new Set(Object.keys(arities));

export function valueRows(value: Value): Scalar[][] {
  return value.kind === 'array' ? value.rows : [[value]];
}

export function evaluateXlsxDynamicArray(name:string, args:Value[], api:Values): Value {
  const count = arities[name];
  if (!count || args.length < count[0]! || args.length > count[1]!) return api.error('#VALUE!');
  const first = args[0]!;
  const values = valueRows(first);
  const optional = (i:number) => args[i] && valueRows(args[i]!)[0]?.[0];
  const arg = (i:number, fallback:number) => {
    const value = optional(i);
    return !value || value.kind === 'blank' ? fallback : api.numeric(value);
  };
  if (first.kind === 'error') return first;
  if (name === 'SEQUENCE') {
    const dimensions = [arg(0,1),arg(1,1)];
    const [rows,cols] = dimensions.map(value => value === undefined ? 0 : Math.trunc(value));
    const start = arg(2,1);
    const step = arg(3,1);
    if (start === undefined || step === undefined || rows! <= 0 || cols! <= 0) return api.error('#VALUE!');
    if (rows! * cols! > api.maximumCells) return api.error('#SPILL!');
    return api.array(Array.from({length:rows!}, (_,row) => Array.from({length:cols!}, (_,col) => {
      const value = start + (row * cols! + col) * step;
      return Number.isFinite(value) ? api.number(value) : api.error('#NUM!');
    })));
  }
  const rows = values.length;
  const cols = values[0]?.length ?? 0;
  if (!rows || !cols || rows * cols > api.maximumCells) return api.error('#CALC!');
  if (name === 'FILTER') {
    const include = valueRows(args[1]!);
    const vertical = include.length === rows && include[0]?.length === 1;
    const horizontal = include.length === 1 && include[0]?.length === cols;
    if (!vertical && !horizontal) return api.error('#VALUE!');
    const flags = include.flat();
    const failure = flags.find(value => value.kind === 'error');
    if (failure) return failure;
    const enabled = flags.map(value => booleanMask(value,api));
    if (enabled.includes(undefined)) return api.error('#VALUE!');
    if (!enabled.some(Boolean)) return args[2] ?? api.error('#CALC!');
    return api.array(vertical ? values.filter((_row,index) => enabled[index])
      : values.map(row => row.filter((_item,index) => enabled[index])));
  }
  const byArgument = optional(name === 'SORT' ? 3 : 1);
  if (byArgument?.kind === 'error') return byArgument;
  const byColumn = byArgument && api.boolean(byArgument);
  const entries = byColumn ? transpose(values) : values;
  const finish = (data:Scalar[][]) => api.array(byColumn ? transpose(data) : data);
  if (name === 'SORT') {
    const id = arg(1,1);
    const order = arg(2,1);
    if (!Number.isInteger(id) || id! < 1 || id! > (byColumn ? rows : cols) || (order !== 1 && order !== -1)) return api.error('#VALUE!');
    return finish(entries.slice().sort((a,b) => compareSort(a[id! - 1]!,b[id! - 1]!,order)));
  }
  const uniqueArgument = optional(2);
  if (uniqueArgument?.kind === 'error') return uniqueArgument;
  const onlyOnce = uniqueArgument && api.boolean(uniqueArgument);
  const key = (cells:Scalar[]) => JSON.stringify(cells.map(item => item.kind === 'text'
    ? ['text',item.value.toLocaleLowerCase('und')] : item.kind === 'error' ? ['error',item.code]
      : item.kind === 'blank' ? [item.kind] : [item.kind,item.value]));
  const groups = Map.groupBy(entries,key);
  const distinct = [...groups.values()].filter(group => !onlyOnce || group.length === 1).map(group => group[0]!);
  return distinct.length ? finish(distinct) : api.error('#CALC!');
}

function booleanMask(value:Scalar, api:Values) {
  if (value.kind === 'text') {
    if (/^TRUE$/iu.test(value.value)) return true;
    if (/^FALSE$/iu.test(value.value)) return false;
    return undefined;
  }
  return api.boolean(value);
}

function transpose(values:Scalar[][]): Scalar[][] {
  return values[0]!.map((_cell,index) => values.map(row => row[index]!));
}

const sortRank = { number:0, text:1, boolean:2, error:3, blank:4 };
function compareSort(a:Scalar,b:Scalar,order:number):number {
  if (a.kind === 'blank' || b.kind === 'blank') return sortRank[a.kind] - sortRank[b.kind];
  const type = sortRank[a.kind] - sortRank[b.kind];
  if (type) return type * order;
  let result = 0;
  if (a.kind === 'number' && b.kind === 'number') result = a.value - b.value;
  if (a.kind === 'text' && b.kind === 'text') result = a.value.localeCompare(b.value,'und',{sensitivity:'base'});
  if (a.kind === 'boolean' && b.kind === 'boolean') result = Number(a.value)-Number(b.value);
  return result * order;
}
