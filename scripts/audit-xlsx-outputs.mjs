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
// Test-only output differential. Register separately from the transaction
// boundary guard. Each inspection runs after apply() has returned a result.
import {registerHooks} from 'node:module';
import {basename} from 'node:path';
import {appendFileSync} from 'node:fs';
import {createHash} from 'node:crypto';
const dest=process.env.XLSX_AUDIT;
const script=basename(process.argv[1]??'');
const seen=new Set();
const digest=object=>createHash('sha256').update(JSON.stringify(object)).digest('hex');
function semantics(ast){
  const sheets=ast.workbook.sheets.map(s=>{
    const m=ast.worksheets.get(s.id);
    const cells=m?.cells.map(c=>{
      const v=c.content;
      const raw=v?.kind==='inlineString'?v.value.text:v?.kind==='sharedString'?ast.sharedStrings[v.index]?.text:
        v?.kind==='date'?v.iso:v?.kind==='error'?v.code:v?.value;
      return [c.reference,typeof raw,raw,c.formula?.text,c.formula?.range?.reference];
    });
    return [s.name,s.kind,s.state??'visible',cells,m?.mergedRanges?.map(r=>r.reference),
      m?.tables?.map(t=>[t.name,t.reference]),m?.drawings?.map(d=>d.kind)];
  });
  return digest([ast.workbook.properties.dateSystem,sheets,ast.workbook.definedNames?.map(n=>[n.name,n.formula])]);
}
if(dest && !script.includes('ast-boundaries')){
  globalThis.xlsxOutputCheck=(session,command,ast,reopen)=>{
    const keys=[...new Set([command.kind,...(command.kind==='document.batch'?command.commands.map(c=>c.kind):[])])]
      .filter(k=>!seen.has(k)||['sheet.setRangeStyle','sheet.mergeCells','sheet.unmergeCells'].includes(k));
    if(!keys.length)return;
    const line={script,kinds:keys};
    try {
      line.ast=semantics(ast);
      for(const mode of ['incremental','full']){
        let compiled;
        try { compiled=session.compile({mode}); }
        catch (error) {
          // Both writers must reject the same damaged relationship. Report
          // the exact issue even when only one of them rejects the package.
          (line.failures??={})[mode]={code:error.code??error.name,issues:error.issues};
          continue;
        }
        if(mode==='incremental') {
          line.parts=compiled.report.changed;
          line.reused=compiled.report.reusedBytes;
          line.unplanned=compiled.report.unplanned;
        }
        const book=reopen(compiled.bytes);
        try{line[mode]=semantics(book.ast());}
        finally{book.close();}
      }
      if(!line.failures) {
        line.sameFiles=line.incremental===line.full;
        line.sameAst=line.ast===line.incremental;
        if(line.sameAst && line.sameFiles) for(const kind of keys)seen.add(kind);
      }
    } catch (e){
      line.code=e.code??e.name;
      if(e.code==='XLSX_UNPLANNED_PART')line.unplanned=e.parts;
    }
    appendFileSync(dest,JSON.stringify(line)+'\n');
  };
  registerHooks({load(url,context,next){
    const source=next(url,context);
    if(!url.endsWith('/engine/xlsxRuntime/session.js')||source.format!=='module')return source;
    const code=Buffer.from(source.source).toString();
    if(!code.includes('return Object.freeze(session);'))throw Error('Missing output audit seam');
    return {...source,source:code.replace('return Object.freeze(session);',`
      const apply=session.apply;
      session.apply=(command, expected)=>{
        const result=apply(command,expected);
        if (result.changed && !encryptedSource && !documentAst.paged)
          globalThis.xlsxOutputCheck(session,command,documentAst,bytes=>createXlsxDocumentSession(filePath,bytes));
        return result;
      };
      return Object.freeze(session);`)};
  }});
}
