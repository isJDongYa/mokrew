// Run this script from an independently built format checkout.
import assert from 'node:assert/strict';
import {copyFileSync, mkdirSync, mkdtempSync, readdirSync, symlinkSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {spawnSync} from 'node:child_process';
import {fileURLToPath} from 'node:url';

const [format]=process.argv.slice(2);
assert.ok(['docx','xlsx','pptx','pdf'].includes(format));
assert.ok(process.env.MOKREW_TEST1_DIR);
const base=resolve('tmp/arch07');
mkdirSync(base,{recursive:true});
const run=mkdtempSync(join(base,'reading-'));
console.log(run);
for(const part of ['scripts','files','screens','temp']) mkdirSync(join(run,part));
symlinkSync(resolve('dist'),join(run,'dist'),'dir');
const helper='check-document-session-desktop.mjs';
for (const file of readdirSync('scripts')) {
  const dest=join(run,'scripts',file);
  if (file===helper) copyFileSync(fileURLToPath(new URL('check-document-read-desktop.mjs',import.meta.url)),dest);
  else if (file==='check-desktop.mjs'||file==='check-'+format+'-session-desktop.mjs') copyFileSync(resolve('scripts',file),dest);
  else symlinkSync(resolve('scripts',file),dest);
}
const key='MOKREW_'+format.toUpperCase()+'_SCENARIO';
const test=spawnSync(process.execPath,[join(run,'scripts/check-desktop.mjs')],{
  stdio:'inherit',env:{...process.env, [key]:'session417', [key+'_ONLY']:'1',
    MOKREW_DOCUMENT_CHECKLIST:'46', MOKREW_DOCUMENT_TREE:resolve('dist/tree'),
    TMPDIR:join(run,'temp'), MOKREW_CHECKLIST_SAVED:join(run,'files'), MOKREW_TEST_SCREENSHOTS:join(run,'screens')},
});
if (test.error) throw test.error;
process.exitCode=test.status??1;
