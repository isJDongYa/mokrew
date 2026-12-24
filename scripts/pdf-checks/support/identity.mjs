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
import { randomUUID } from 'node:crypto';
import { execFileSync } from 'node:child_process';
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

export const openssl = process.env.MOKREW_TEST_OPENSSL ?? 'openssl';

// Keep key material out of document fixtures, saved copies and verification logs.
function issueTestIdentity(directory) {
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
  const root = readFileSync(join(directory, 'root.pem'), 'utf8');
  return root;
}

function withTestIdentity(use) {
  const directory = mkdtempSync(join(tmpdir(), 'mokrew-signing-'));
  try {
    return use(directory, issueTestIdentity(directory));
  } finally {
    rmSync(directory, { recursive: true, force: true });
  }
}

export async function withSigningFixture(run) {
  const directory = mkdtempSync(join(tmpdir(), 'mokrew-signing-'));
  try {
    return await run(directory, issueTestIdentity(directory));
  } finally {
    rmSync(directory, { recursive: true, force: true });
  }
}

export function exportTestIdentity(path, password) {
  return withTestIdentity((directory, root) => {
    execFileSync(openssl, ['pkcs12', '-export', '-in', 'signer.pem', '-inkey', 'signer.key',
      '-certfile', 'root.pem', '-passout', 'pass:' + password, '-out', path],
    { cwd: directory, stdio: 'pipe' });
    return root;
  });
}

export function signTestData(input) {
  return withTestIdentity((directory, root) => {
    const der = execFileSync(openssl, ['cms', '-sign', '-md', 'sha256', '-binary',
      '-signer', 'signer.pem', '-inkey', 'signer.key', '-outform', 'DER'], { cwd: directory, input });
    return { der, root };
  });
}

export async function importTestIdentity({ project, send }, password) {
  const path = join(project, randomUUID() + '.p12');
  try {
    const root = exportTestIdentity(path, password);
    const [certificate] = await send('document.pdfSigningImport', { path, password });
    return { id: certificate.id, root };
  } finally {
    rmSync(path, { force: true });
  }
}
