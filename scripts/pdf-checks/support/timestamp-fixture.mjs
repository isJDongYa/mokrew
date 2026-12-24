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
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { realpathSync, writeFileSync } from 'node:fs';
import { basename, dirname, join } from 'node:path';
import { tmpdir } from 'node:os';
import { TimeStampReq, TimeStampResp } from 'pkijs';
import { openssl, withSigningFixture } from './identity.mjs';
import { sha } from './runtime.mjs';

// Issue each role independently. Only the current test process trusts this local root.
export async function withTimestampFixture(work) {
  // Node reads extra trust anchors only at startup. Keep them scoped to one child.
  const flag = '--timestamp-test-child';
  if (process.argv[2] !== flag) {
    return withSigningFixture(async directory => {
      execFileSync(process.execPath,[process.argv[1],flag],{
        env:{ ...process.env, NODE_EXTRA_CA_CERTS:join(directory,'root.pem') },
        stdio:'inherit',timeout:180000,
      });
    });
  }
  const root = realpathSync(process.env.NODE_EXTRA_CA_CERTS);
  const directory = dirname(root);
  assert.equal(dirname(directory),realpathSync(tmpdir()));
  assert.match(basename(directory),/^mokrew-signing-[\w-]{6}$/u);
  assert.equal(basename(root),'root.pem');
  const run = (...args) => execFileSync(openssl, args, { cwd: directory, stdio: 'pipe', timeout: 15000 });
  const file = name => join(directory,name);
  function issue(name, subject, policy) {
    const key = file(name+'.key');
    const pem = file(name+'.pem');
    writeFileSync(file(name+'.ext'),'basicConstraints=critical,CA:FALSE\n'+policy+'\n');
    run('req','-new','-nodes','-newkey','rsa:2048','-subj',subject,'-keyout',key,'-out',name+'.csr');
    run('x509','-req','-in',name+'.csr','-CA',root,'-CAkey','root.key','-CAcreateserial',
      '-days','1','-sha256','-extfile',name+'.ext','-out',pem);
    return { key, pem };
  }
  const tsa = issue('tsa','/CN=Mokrew Synthetic Time Stamp Authority',
    'keyUsage=critical,digitalSignature\nextendedKeyUsage=critical,timeStamping');
  const signer = { key:file('signer.key'), pem:file('signer.pem') };
  writeFileSync(file('tsa-serial'),'015AFE00\n');
  const config = file('tsa.cnf');
  writeFileSync(config,[
    '[tsa]', 'default_tsa = local', '[local]', 'serial = '+file('tsa-serial'),
    'signer_cert = '+tsa.pem, 'certs = '+root, 'signer_key = '+tsa.key,
    'signer_digest = sha256', 'default_policy = 1.3.6.1.4.1.55555.32.1',
    'digests = sha256', 'ess_cert_id_alg = sha256', '',
  ].join('\n'));
  function reply(bytes) {
    const query = file('request.tsq');
    writeFileSync(query,bytes);
    const response = run('ts','-reply','-config',config,'-queryfile',query);
    assert.equal(TimeStampResp.fromBER(response).status.status,0);
    return response;
  }
  function localService(endpoint) {
    const claims = [];
    async function request(url,options) {
      assert.equal(url,endpoint);
      assert.equal(options.method,'POST');
      assert.equal(options.headers['content-type'],'application/timestamp-query');
      const bytes = Buffer.from(options.body);
      assert.ok(bytes.length < 150);
      const query = TimeStampReq.fromBER(bytes);
      assert.ok(query.nonce && query.certReq);
      claims.push(sha(bytes));
      return new Response(reply(bytes),{headers:{'content-type':'application/timestamp-reply'}});
    }
    return { request, claims };
  }
  return work({ directory, signer, tsa, root, issue, run, reply, localService });
}
