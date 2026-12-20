import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import test from 'node:test';
import { fileURLToPath } from 'node:url';
import { buildId } from '../document-check.mjs';
import { desktopOutputs } from './support/desktop-outputs.mjs';
import { fixtures, out, sample, sha, verifier } from './support/runtime.mjs';

test('Match the marked regions, redacted outputs and denied removal to the desktop report',()=>{
  const saved=desktopOutputs('regionReports');
  const report=JSON.parse(readFileSync(join(saved,'regions.json')));
  for(const item of report.cases)assert.equal(sha(sample(item.name)),item.source);
  const script=fileURLToPath(new URL('./support/marked-regions.py',import.meta.url));
  execFileSync(verifier,[script,fixtures,saved,out,buildId()],{stdio:'inherit',timeout:90000});
});
