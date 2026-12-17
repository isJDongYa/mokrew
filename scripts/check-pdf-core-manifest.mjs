import test from 'node:test';
import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {fileURLToPath} from 'node:url';
import {join,resolve} from 'node:path';
import {readFileSync,realpathSync} from 'node:fs';
import {out,sha} from './pdf-core-runtime.mjs';

test('PDF-K-221 matches every tree material, controlled input and relocated fixture, rejects altered files and foreign locks',()=>{
  const tree=realpathSync(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
  const manifest=resolve(process.env.MOKREW_PDF_BUILD_RECORD);
  const data=JSON.parse(readFileSync(manifest));
  const git=(...args)=>execFileSync('git',args,{encoding:'utf8'}).trim();
  assert.equal(realpathSync(data.worktree),realpathSync(process.cwd()));
  assert.equal(data.branch,git('branch','--show-current'));
  assert.equal(data.revision,git('rev-parse','HEAD'));
  assert.equal(data.diff,sha(execFileSync('git',['diff','--binary','HEAD'],{maxBuffer:512*1024**2})));
  assert.equal(data.lock,sha(readFileSync('package-lock.json')));
  for(const [file,expected] of Object.entries(data.files))if(expected)assert.equal(sha(readFileSync(file)),expected,file);
  assert.deepEqual(git('status','--porcelain','-z','--untracked-files=all'),data.status.join('\0').trim());
  const fonts=JSON.parse(readFileSync(join(manifest,'../../字体基线.json')));
  for(const [file,expected] of Object.entries(fonts))assert.equal(sha(readFileSync(file)),expected,file);
  for(const [key,expected] of Object.entries(data.providers))assert.equal(sha(readFileSync(process.env[key])),expected,key);
  execFileSync(process.env.MOKREW_PDF_VERIFY_PYTHON??'python3',
    [fileURLToPath(new URL('check-pdf-core-manifest.py',import.meta.url)),manifest,process.env.MOKREW_TEST1_DIR,tree,out],
    {stdio:'inherit',timeout:90000});
  const receipt=JSON.parse(readFileSync(join(out,'identity.json')));
  assert.equal(receipt.build,data.build);
  assert.equal(receipt.manifest,sha(readFileSync(manifest)));
});
