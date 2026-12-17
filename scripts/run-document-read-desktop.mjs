// Run this script from an independently built format checkout.
import assert from 'node:assert/strict';
import {copyFileSync, mkdirSync, mkdtempSync, readdirSync, symlinkSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {spawnSync} from 'node:child_process';
import {fileURLToPath} from 'node:url';

const [format,kind='session417']=process.argv.slice(2);
const device=['device','identity'].includes(kind);
const scenario=device?'session417':kind;
const flow = scenario==='flow417';
assert.ok(scenario==='session417' || (format==='docx' && flow));
assert.ok(['docx','xlsx','pptx','pdf'].includes(format));
assert.ok(process.env.MOKREW_TEST1_DIR);
const base=resolve(device?'tmp/phase2':'tmp/arch07');
mkdirSync(base,{recursive:true});
const run=mkdtempSync(join(base,device?kind+'-':'reading-'));
console.log(run);
for(const part of ['scripts','files','screens','temp']) mkdirSync(join(run,part));
symlinkSync(resolve('dist'),join(run,'dist'),'dir');
const helper=flow?'check-docx-flow-desktop.mjs':'check-document-session-desktop.mjs';
for (const file of readdirSync('scripts')) {
  const dest=join(run,'scripts',file);
  if (file===helper) copyFileSync(fileURLToPath(new URL(device?'check-document-'+kind+'-desktop.mjs':flow?'check-document-reflow-desktop.mjs':'check-document-read-desktop.mjs',import.meta.url)),dest);
  else if (file==='check-desktop.mjs'||file==='check-'+format+'-session-desktop.mjs') copyFileSync(resolve('scripts',file),dest);
  else symlinkSync(resolve('scripts',file),dest);
}
const key='MOKREW_'+format.toUpperCase()+'_SCENARIO';
const test=spawnSync(process.execPath,[join(run,'scripts/check-desktop.mjs')],{
  stdio:'inherit',env:{...process.env, [key]:scenario, [key+'_ONLY']:'1',
    MOKREW_DOCUMENT_CHECKLIST:flow?'42':'46', MOKREW_DOCUMENT_TREE:resolve('dist/tree'),
    TMPDIR:join(run,'temp'), MOKREW_CHECKLIST_SAVED:join(run,'files'), MOKREW_TEST_SCREENSHOTS:join(run,'screens')},
});
if (test.error) throw test.error;
process.exitCode=test.status??1;
