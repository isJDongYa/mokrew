// Directional formulas do not use a script evaluator. Unknown expressions keep their original cached fields.
type Block = {type?:unknown; id?:unknown; text?:unknown; rows?:unknown};
type Cell = { blocks?:Block[]; colSpan?:number; verticalMerge?:string; gridColumnIndex?:number };
function locate(blocks:readonly Block[], paragraphId:string): {grid:Cell[][]; row:number; column:number} | undefined {
  for (const block of blocks) {
    if (block.type !== 'table' || !Array.isArray(block.rows)) continue;
    const grid:Cell[][] = block.rows.map(row => row.cells ?? []);
    for (const [row,cells] of grid.entries()) for (const [column,cell] of cells.entries()) {
      const children = cell.blocks ?? [];
      if (children.some(item=>item.id===paragraphId)) return {grid,row,column};
      const nested = locate(children,paragraphId);
      if (nested) return nested;
    }
  }
}

function rmb(amount:number):string | undefined {
  const cents = Math.round(Math.abs(amount)*100);
  if (!Number.isSafeInteger(cents) || cents >= 1e14) return;
  const digits = '零壹贰叁肆伍陆柒捌玖';
  const integer = String(Math.floor(cents/100));
  let label = amount<0 ? '负' : '', zero=false;
  for (let n=0;n<integer.length;n++) {
    const i = integer.length - n - 1, digit = Number(integer[n]);
    if (digit) {
      if (zero && n) label+='零';
      label+=digits.charAt(digit) + ['', '拾','佰','仟'][i%4]!;
      zero=false;
    } else zero=true;
    if (i && i%4===0 && Number(integer.slice(Math.max(0,n-3),n+1))) label+=i===8?'亿':'万';
  }
  label+=(integer==='0'?'零':'')+'元';
  const j = Math.floor(cents%100/10), f = cents%10;
  if (!j&&!f) return label+'整';
  if (j) label+=digits.charAt(j)+'角';
  else if (integer!=='0') label+='零';
  if (f) label+=digits.charAt(f)+'分';
  return label;
}

export function wordTableFormula(blocks:readonly Block[], paragraphId:string, instruction:string):string | undefined {
  return wordTableFormulaDetails(blocks, paragraphId, instruction)?.result;
}

function address(row:number,column:number) {
  let letters = '';
  for (let i=column+1;i>0;i=Math.floor((i-1)/26)) letters=String.fromCharCode(65+(i-1)%26)+letters;
  return letters+(row+1);
}

export function wordTableFormulaDetails(blocks:readonly Block[], paragraphId:string, instruction:string) {
  const match = /^\s*=\s*(SUM|AVERAGE|MAX|MIN|COUNT)\s*\(\s*(ABOVE|BELOW|LEFT|RIGHT)\s*\)\s*(?:\\#\s*"(0(?:\.00)?|#,##0\.00)"|\\\*\s*(DBNUM2)\s*)?\s*$/iu.exec(instruction);
  if (!match) return;
  const location = locate(blocks,paragraphId);
  if (!location) return;
  const {grid,row,column}=location;
  if (grid.some(cells=>cells.some((cell,i)=>(cell.colSpan??1)>1||cell.verticalMerge||cell.gridColumnIndex!==undefined&&cell.gridColumnIndex!==i))) return;
  const direction = match[2]!.toUpperCase();
  const source = direction==='ABOVE' ? grid.slice(0,row).map(r=>r[column])
    : direction==='BELOW' ? grid.slice(row+1).map(r=>r[column])
    : direction==='LEFT' ? grid[row]!.slice(0,column) : grid[row]!.slice(column+1);
  const vertical = direction==='ABOVE' || direction==='BELOW';
  const y = direction==='ABOVE' ? 0 : direction==='BELOW' ? row+1 : row;
  const x = direction==='LEFT' ? 0 : direction==='RIGHT' ? column+1 : column;
  const range = source.length ? address(y,x)+':'+address(y+(vertical?source.length-1:0),x+(vertical?0:source.length-1)) : '';
  let blank = 0;
  const values = source.flatMap(cell=>{
    const text = cell?.blocks?.map(b=>String(b.text ?? '')).join(' ').trim() ?? '';
    if (!text) blank++;
    if (!/^[+-]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?$/u.test(text)) return [];
    const value = Number(text.replaceAll(',',''));
    return Number.isFinite(value)?[value]:[];
  });
  const op = match[1]!.toUpperCase();
  const scope = { target:address(row,column), range, blank, numeric:values.length, text:source.length-values.length-blank };
  if (!values.length && op !== 'COUNT') return { ...scope, result: undefined };
  const sum = values.reduce((a,b)=>a+b,0);
  const result = op==='AVERAGE'?sum/values.length:op==='COUNT'?values.length:op==='MAX'?values.reduce((a,b)=>Math.max(a,b))
    :op==='MIN'?values.reduce((a,b)=>Math.min(a,b)):sum;
  if (!Number.isFinite(result)) return;
  const formatted = match[4] ? rmb(result) : match[3] ? new Intl.NumberFormat('en-US',{useGrouping:match[3].includes(','),
    minimumFractionDigits:match[3]==='0'?0:2,maximumFractionDigits:match[3]==='0'?0:2}).format(result) : String(Number(result.toPrecision(15)));
  return { ...scope, result:formatted };
}
