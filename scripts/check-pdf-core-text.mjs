import assert from 'node:assert/strict';
import { test } from 'node:test';
import { execFileSync } from 'node:child_process';
import { existsSync,readFileSync,writeFileSync,mkdirSync } from 'node:fs';
import { createRequire } from 'node:module';
import { join,resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
const folder=resolve(process.argv[2]);
const output=resolve(process.argv[3]);
const src=join(folder,'pdf-ui-visual-native-backgrounds-20261210.pdf');
const bytes=readFileSync(src);
const root=resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree','node_modules/@mokrew/growth.document.pdf/dist');
const load=path=>import(pathToFileURL(join(root,'engine/pdfRuntime',path+'.js')));
const {createPdf2DocumentSession:open,previewPdfDocumentAstCommand:preview}=await load('editing/pdfDocumentSession');
const {readPdfAgentAst:read}=await load('document/pdfAgentAst');
const {compilePdfDocumentAst:compile,pdfAstCompilationChanges:changes}=await load('document/pdfDocumentCompiler');
const {parsePdfDocumentAst:parse}=await load('document/pdfDocumentAst');
const environmentBonds={ requireById: id=>({
  'mokrew.trait.environment.filesystem':{ existsSync,readFileSync },
  'mokrew.trait.environment.module':{createRequire},
}[id]) };
const runs=ast=>read(ast,{scope:'text'},{environmentBonds}).items;
const coords=run=>[run.x,run.y,run.fontName,run.fontSize,run.editorAppearance];
const positions=items=>Object.fromEntries(items.map(item=>[item.text,coords(item)]));
const near=(value,target)=>assert.ok(Math.abs(value-target)<.5,'actual '+value+' expected '+target);
mkdirSync(output,{recursive:true});
for (const [flow,expected] of [['inline',154.97],['preserve-position',171.57]]) {
  test('PDF-K-121/122/123/125 native mixed style range '+flow,()=>{
    const session=open(src,bytes,{environmentBonds});
    const initial=session.ast();
    const prior=runs(initial);
    const original=positions(prior);
    const bold=prior.find(run=>run.text==='BOLD ');
    near(original.Italic[0],171.57);
    const intent={operation:'replaceText',flow,pageNumber:1,target:bold.editTarget,
      replacements:[{start:0,end:4,text:'RED'}]};
    const longer={...intent,flow:'preserve-position',replacements:[{start:0,end:4,text:'BOLD PLUS'}]};
    assert.throws(()=>preview(initial,longer,environmentBonds),/覆盖相邻文字/u);
    assert.throws(()=>session.apply(longer),/覆盖相邻文字/u);
    assert.equal(session.ast(),initial);
    assert.deepEqual(compile(initial),bytes);
    const staged=preview(initial,intent,environmentBonds);
    assert.equal(session.ast(),initial);
    const assertResult=ast=>{
      const items=runs(ast);
      assert.equal(items.map(run=>run.text).join(''),prior.map(run=>run.text).join('').replace('BOLD','RED'));
      const after=positions(items);
      for (const key of ['Plain ','White native text','Image base','Turn type','Unchanged footer']) {
        assert.deepEqual(after[key],original[key],key);
      }
      assert.deepEqual(coords(items.find(run=>run.text.startsWith('RED'))),coords(bold));
      near(after.Italic[0],expected);
      near(after.Italic[1],264);
      assert.deepEqual(after.Italic.slice(2),original.Italic.slice(2));
      assert.equal(read(ast,{scope:'search',query:'RED'},{environmentBonds}).items.length,1);
      assert.equal(read(ast,{scope:'search',query:'BOLD'},{environmentBonds}).items.length,0);
      return after.Italic.slice(0,2);
    };
    const candidate=assertResult(staged);
    assert.equal(session.apply(intent).changed,true);
    const committed=assertResult(session.ast());
    assert.deepEqual(changes(session.ast()).objects,['11 0']);
    session.undo();
    assert.deepEqual(runs(session.ast()),prior);
    session.redo();
    assertResult(session.ast());
    const ast=session.ast();
    const saved=Buffer.from(session.serialize());
    assert.deepEqual(saved.subarray(0,bytes.length),bytes);
    const reopened=assertResult(parse(saved));
    assert.deepEqual(candidate,committed);
    assert.deepEqual(committed,reopened);
    assert.deepEqual(runs(initial),prior);
    const file=join(output,flow+'.pdf');
    writeFileSync(file,saved);
    const external=execFileSync(process.env.MOKREW_PDF_VERIFY_PYTHON ?? 'python3',['-c',
      'import sys,pypdf; print(pypdf.PdfReader(sys.argv[1],strict=True).pages[0].extract_text())',file],{encoding:'utf8'});
    assert.match(external,/Plain\s*RED\s*Italic/u);
    assert.doesNotMatch(external,/BOLD/u);
    const image=execFileSync(process.env.MOKREW_PDF_VERIFY_PYTHON ?? 'python3',['-c',
      'import sys,pymupdf as f; a=f.open(sys.argv[1]); b=f.open(sys.argv[2]); assert len(a)==len(b)==1; p=a[0]; q=b[0]; '+
      'assert all(p.get_pixmap(clip=r).samples==q.get_pixmap(clip=r).samples for r in [(0,0,p.rect.width,p.rect.height-295),(0,p.rect.height-240,p.rect.width,p.rect.height)]); '+
      'print(q.search_for("RED")[0])',src,file],{encoding:'utf8'});
    writeFileSync(join(output,flow+'.json'),JSON.stringify({source:src,flow,original:original.Italic.slice(0,2),candidate,committed,reopened,
      objectChanges:changes(ast),independent:image.trim()},null,2));
    console.log({flow,original:original.Italic.slice(0,2),candidate,committed,reopened});
  });
}
