// Repeat the native embedded-XLSX steps separately from the Agent task.
// Each worker owns its own runtime, all workbook parts are compared, and
// only one observation per group is used for process-pair comparisons.
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {createHash} from 'node:crypto';
import {nativeStagePairs} from './pptx-native-stage-pairs.mjs';
import {unzipSync} from 'fflate';

const sha=data=>createHash('sha256').update(data).digest('hex');
const [left,right,inputs]=process.argv.slice(2);
if(left==='--worker'){
  const api=await import(pathToFileURL(resolve(right,'node_modules/@mokrew/document/dist/drawing/chartWorkbook.js')));
  const files={};
  for(const sample of ['P078','P138']){
    const original=readFileSync(join(inputs,sample+'.pptx'));
    const packageParts=unzipSync(original),path=Object.keys(packageParts).find(p=>p.endsWith('.xlsx'));assert(path);
    const bytes=packageParts[path];
    const result=files[sample]={input:sha(original),path,workbook:sha(bytes),parse:[],edit:[],write:[],verify:[]};
    const measure=(key,fn)=>{
      const start=performance.now(),value=fn();
      result[key].push(performance.now()-start);return value;
    };
    const captures=[];
    for(let turn=0;turn<32;turn++){
      const book=measure('parse',()=>api.parseChartWorkbookAst(bytes));
      const sheet=book.sheets[0],value=71+turn;
      assert(!book.signed);assert(!sheet.protected);assert.notEqual(sheet.cells.B3.value,value);
      const pending={[sheet.name.toLowerCase()+'!B3']:value};
      const child=measure('edit',()=>api.editChartWorkbookAst(book,pending));
      assert.deepEqual(child.changes,[{sheet:sheet.name,cell:'B3',value}]);
      const output=measure('write',()=>api.writeChartWorkbook(bytes,child.changes,{hostFormat:'pptx',simpleText:true}));
      const revised=measure('verify',()=>api.parseChartWorkbookAst(output));
      assert.equal(revised.sheets[0].cells.B3.value,value);
      assert.notEqual(sheet.cells.B3.value,value);
      captures.push(Object.entries(unzipSync(output)).map(([name,data])=>[name,sha(data)]));
    }
    result.parts=sha(JSON.stringify(captures));assert.equal(sha(bytes),result.workbook);
  }
  process.stdout.write(JSON.stringify(files));
}else nativeStagePairs(import.meta.url,['input', 'path', 'workbook', 'parts']);
