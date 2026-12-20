import { execFileSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import { verifier } from './runtime.mjs';

export function verify(name, ...args) {
  const script = fileURLToPath(new URL('./standard-' + name + '.py', import.meta.url));
  execFileSync(verifier, [script, ...args], { stdio: 'inherit' });
}
