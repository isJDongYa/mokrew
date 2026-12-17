// Extract a representative standalone expression from the local regression
// corpus. Skip references, volatile data and any function needing a provider.
import {registerHooks} from 'node:module';
import {appendFileSync} from 'node:fs';
import {basename} from 'node:path';
import {serializeXlsxFormula,visitXlsxFormula} from '../dist/tree/node_modules/@mokrew/document/dist/xlsx/formula-language.js';
const out=process.env.XLSX_EXAMPLES;
const script=basename(process.argv[1]);
const observed=new Map();
globalThis.xlsxFormulaCase=(fn,args)=>{
  const value=fn(...args);
  const ast=args[0];
  if (!out || !['number','boolean','text','array'].includes(value?.kind)) return value;
  const name=ast.name;
  if (!name || name.length>50 || observed.get(name)?.length>=6) return value;
  let standalone=true;
  visitXlsxFormula(ast,node=>{
    if (['reference','range','axisRange','structured','name','externalName','spill'].includes(node.kind) ||
      /^(?:CUBE.*|RTD|WEBSERVICE|DDE|STOCKHISTORY|HYPERLINK|INDIRECT|OFFSET|RAND.*|TODAY|NOW|INFO|CELL|GETPIVOTDATA)$/iu.test(node.name??'')) standalone=false;
    return standalone;
  });
  if (!standalone) return value;
  const formula=serializeXlsxFormula(ast);
  if (formula.length>300 || /https?:|file:|\\|[!\[\]]/iu.test(formula)) return value;
  const list=observed.get(name)??[];
  if (!list.includes(formula)) list.push(formula);
  observed.set(name,list);
  return value;
};
registerHooks({load(url,context,next){
  const source=next(url,context);
  if(!url.endsWith('/engine/xlsxRuntime/spreadsheet/formulaCalculation.js'))return source;
  return {...source,source:Buffer.from(source.source).toString().replace('function evaluateCall(',
    'function evaluateCall(...args){return globalThis.xlsxFormulaCase(originalCall,args)}\nfunction originalCall(')};
}});
process.once('beforeExit',()=>{
  if(out && observed.size)appendFileSync(out,JSON.stringify({script,examples:Object.fromEntries(observed)})+'\n');
});
