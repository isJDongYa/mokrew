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
// Run only on the licensor's machine. The program never opens a private key at build time.
import { createPublicKey, generateKeyPairSync, sign } from 'node:crypto';
import { mkdirSync, writeFileSync, readFileSync, lstatSync, realpathSync } from 'node:fs';
import { homedir } from 'node:os';
import { join, relative, resolve, sep } from 'node:path';
import { domain, validateOrder } from '../packages/tree/src/license-grant.ts';
import { reserveOrder } from './license-ledger.mjs';
import { digest, policy, project, root, termsId, validatePolicy } from './license-policy.mjs';

const [task, id, orderPath, destination] = process.argv.slice(2);
if (!['init','issue'].includes(task) || !/^[a-z0-9][a-z0-9.-]{0,63}$/u.test(id ?? '') ||
  (task === 'issue' && (!orderPath || !destination))) {
  throw new Error('用法  npm run license:issuer -- init <key-id> 或 issue <key-id> <订单文件> <输出文件>');
}
const vault = join(homedir(),'.config','mokrew-issuer');
const outside = dir => {
  const path = relative(realpathSync(root),realpathSync(dir));
  if (!path.startsWith('..'+sep) && path !== '..') throw new Error('私钥、订单和已签凭证须保存在仓库外');
};
mkdirSync(vault,{ recursive:true,mode:0o700 });
outside(vault);
const info = lstatSync(vault);
if (!info.isDirectory() || process.platform !== 'win32' && (info.mode & 0o077)) throw new Error('签发目录应仅当前用户可读写');
const keyFile = join(vault,id+'.pem');
if (task === 'init') {
  if (Object.hasOwn(policy.issuers,id)) throw new Error('签发人标识已存在');
  const { publicKey,privateKey } = generateKeyPairSync('ed25519');
  writeFileSync(keyFile,privateKey.export({ type:'pkcs8',format:'pem' }),{ mode:0o600,flag:'wx' });
  policy.issuers[id] = publicKey.export({type:'spki',format:'pem'});
  writeFileSync(join(root,'LICENSES/policy.json'),JSON.stringify(policy,null,2)+'\n');
  console.log('已登记签发公钥。请安全备份仓库外的私钥文件',keyFile);
} else {
  validatePolicy();
  outside(orderPath);
  outside(resolve(destination,'..'));
  const order = JSON.parse(readFileSync(orderPath,'utf8'));
  validateOrder(order,{...policy,version:project.version,termsId:termsId()});
  const stat = lstatSync(keyFile);
  if (!stat.isFile() || process.platform !== 'win32' && (stat.mode & 0o077)) throw new Error('私钥文件权限异常');
  const privateKey = readFileSync(keyFile);
  if (createPublicKey(privateKey).export({type:'spki',format:'pem'}) !== policy.issuers[id]) throw new Error('私钥与登记的公钥不符');
  const payload = Buffer.from(JSON.stringify(order)).toString('base64url');
  const signature = sign(null,Buffer.from(domain+payload),privateKey).toString('base64url');
  reserveOrder(vault,order,digest(payload));
  writeFileSync(destination,JSON.stringify({keyId:id,payload,signature})+'\n',{flag:'wx',mode:0o600});
  console.log('已签发订单',order.order);
}
