// Run as a test-only --import hook. Only kinds, outcomes and module names
// leave the process. Never record commands, cell contents or credentials.
import { registerHooks } from 'node:module';
import { appendFileSync } from 'node:fs';
import { basename } from 'node:path';
import { threadId } from 'node:worker_threads';
const output = process.env.XLSX_TRACE;
const entries = new Map();
const runs = [];
const script = basename(process.argv[1] ?? 'test');
function hit(kind,route,outcome) {
  const id = [script,kind,route,outcome].join('\t');
  entries.set(id,(entries.get(id) ?? 0)+1);
}
if (output && !script.includes('ast-boundaries')) {
  globalThis.xlsxTransactionProbe = {
    adapter() {hit('workbook.copyWorksheetFrom','service','call');},
    internal(kind) { if (['sheet.appendRecordGrid','sheet.compactDataRows','sheet.writeAnalysisCells'].includes(kind)) hit(kind,'internal','call'); },
    call(fn,args,level) {
      const kind = args[1]?.kind ?? 'invalid';
      const row = {kind,route:level};
      runs.push(row);
      try {
        const response = fn(...args);
        const changed = response?.result?.changed;
        hit(kind,row.route,changed === true ? 'change' : changed === false ? 'noop' : 'validation');
        if(changed && level==='domain'){
          const command=args[1];
          const attributes=['formula','content','value','tableId','sourceSheetId','criteria','columnId','hasHeader','style','range','reference']
            .filter(field=>Object.hasOwn(command,field));
          const type=command?.formula?.kind??command?.content?.kind??command?.criteria?.kind;
          if(typeof type==='string'&&/^[a-zA-Z]{1,35}$/u.test(type)) attributes.push(type);
          else if(Object.hasOwn(command,'value'))attributes.push(command.value===null?'null':typeof command.value);
          hit(kind,'branch-'+row.route,attributes.join(',')||'default');
        }
        return response;
      } catch (error) {
        hit(kind,row.route,'reject');
        throw error;
      } finally {runs.pop();}
    },
    formula(fn,args,local) {
      const output = fn(...args);
      if (local) {
        hit('LAMBDA','lexical-call',output?.kind ?? 'other');
        return output;
      }
      const name = args[0].name;
      if (/^[A-Z][A-Z0-9.]{0,50}$/u.test(name) && output?.kind !== 'error')
        hit(name,'function',output?.kind ?? 'other');
      return output;
    },
    source() { if (runs.length) runs.at(-1).route = 'source'; },
    visit(name) {
      if (!runs.length) return;
      hit(runs.at(-1).kind,name,'forbidden');
      if (name === 'xlsxXmlPartBytes') {
        const stack = Error().stack.split('\n').slice(3,10).map(line => line.split('/').at(-1).replace(/:\d+\)?$/u,'')).join(' ');
        hit(runs.at(-1).kind,stack,'bytes');
      }
      if (process.env.XLSX_STRICT_TRACE) throw new Error('XLSX unexpected '+name+' during '+runs.at(-1).kind);
    }
  };
  registerHooks({load(url,context,next) {
    const loaded = next(url,context);
    if (loaded.format !== 'module') return loaded;
    if (url.endsWith('/growth.documents/dist/documents.js')) {
      const source=Buffer.from(loaded.source).toString().replace(/(async copyWorkbookSheet\(destination, command\) \{)/u,'$1 globalThis.xlsxTransactionProbe.adapter();');
      return {...loaded,source};
    }
    if (!url.includes('/engine/xlsxRuntime/')) return loaded;
    let source = Buffer.from(loaded.source).toString();
    if (url.endsWith('/opc/workbookPartEdits.js'))
      source=source.replace(/(function applyXlsxMaterializedGridEdit\(entries, edit, options\) \{)/u,'$1 globalThis.xlsxTransactionProbe.internal(edit.kind);');
    if (url.endsWith('/spreadsheet/formulaCalculation.js')) {
      source = source.replace('function evaluateCall(', 'function evaluateCall(...args){ return globalThis.xlsxTransactionProbe.formula(tracedCall,args,args[2]?.lexical?.has(lexicalXlsxName(args[0].name))); }\nfunction tracedCall(');
    }
    if (url.endsWith('/editor/transaction.js')) {
      for (const [name,level] of [['applyOne','domain'],['applyXlsxTransaction','transaction']]) {
        const pattern = 'function '+name+'(';
        if (!source.includes(pattern)) throw new Error('Missing XLSX test instrumentation '+name);
        source = source.replace(pattern,'function '+name+'(...args){return globalThis.xlsxTransactionProbe.call(traced'+name+',args,"'+level+'");}\nfunction traced'+name+'(');
      }
      source = source.replace(/(function stageSourceEdit\([^\n]*\) \{)/u,'$1 globalThis.xlsxTransactionProbe.source();');
    }
    source = source.replace(/(export function (xlsxXmlPartBytes|serializeXlsxXmlTree|compileXlsxArchive|materializeXlsxWorkbookAst|writeXlsxWorkbookChanges|parseXlsxWorkbookAst)\([^\n]*?\) \{)/gu,
      '$1 globalThis.xlsxTransactionProbe.visit("$2");');
    return {...loaded,source};
  }});
  process.once('exit',() => {
    if (entries.size) appendFileSync(output,[...entries].map(([key,count]) => key+'\t'+count+'\t'+process.pid+'.'+threadId+'\n').join(''));
  });
}
