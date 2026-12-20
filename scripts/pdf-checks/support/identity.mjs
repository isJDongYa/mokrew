import { randomUUID } from 'node:crypto';
import { execFileSync } from 'node:child_process';
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

export const openssl = process.env.MOKREW_TEST_OPENSSL ?? 'openssl';

// Keep key material out of document fixtures, saved copies and verification logs.
export async function importTestIdentity({ project, send }, password) {
  const directory = mkdtempSync(join(tmpdir(), 'mokrew-signing-'));
  const path = join(project, randomUUID() + '.p12');
  try {
    const run = (...args) => execFileSync(openssl, args, { cwd: directory, stdio: 'pipe' });
    run('req', '-new', '-newkey', 'rsa:2048', '-nodes', '-x509', '-days', '2',
      '-subj', '/CN=Mokrew Local Test Root', '-keyout', 'root.key', '-out', 'root.pem',
      '-addext', 'basicConstraints=critical,CA:TRUE', '-addext', 'keyUsage=critical,keyCertSign,cRLSign');
    run('req', '-new', '-newkey', 'rsa:2048', '-nodes', '-subj', '/CN=Mokrew Test Signer',
      '-keyout', 'signer.key', '-out', 'request.csr');
    writeFileSync(join(directory, 'signer.ext'),
      'basicConstraints=critical,CA:FALSE\nkeyUsage=critical,digitalSignature,nonRepudiation\n');
    run('x509', '-req', '-in', 'request.csr', '-CA', 'root.pem', '-CAkey', 'root.key',
      '-CAcreateserial', '-days', '1', '-extfile', 'signer.ext', '-out', 'signer.pem');
    run('pkcs12', '-export', '-in', 'signer.pem', '-inkey', 'signer.key',
      '-certfile', 'root.pem', '-passout', 'pass:' + password, '-out', path);
    const [certificate] = await send('document.pdfSigningImport', { path, password });
    return { id: certificate.id, root: readFileSync(join(directory, 'root.pem'), 'utf8') };
  } finally {
    rmSync(path, { force: true });
    rmSync(directory, { recursive: true, force: true });
  }
}
