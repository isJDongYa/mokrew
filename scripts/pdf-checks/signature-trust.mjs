import { execFileSync } from 'node:child_process';
import test from 'node:test';
import { fileURLToPath } from 'node:url';
import { desktopOutputs } from './support/desktop-outputs.mjs';
import { fixtures, out, sample, verifier } from './support/runtime.mjs';

test('Verify each desktop approval against the test root and an empty trust store',()=>{
  sample('pdf-31-control-room-signoff.pdf');
  sample('test-30-signature-root.pem');
  const script=fileURLToPath(new URL('./support/signature-trust.py',import.meta.url));
  execFileSync(verifier,[script,fixtures,desktopOutputs('pdf31Signing'),out],
    {stdio:'inherit',timeout:120000});
});
