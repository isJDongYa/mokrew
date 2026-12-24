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
// This module is preloaded only inside the isolated local desktop test profile.
import assert from 'node:assert/strict';
import {connect} from 'node:net';
import {subscribe} from 'node:diagnostics_channel';
import {writeFileSync,renameSync} from 'node:fs';
import {join} from 'node:path';
import {performance} from 'node:perf_hooks';

assert.equal(process.platform,'darwin');
const begin=performance.now();
const proof=join(process.env.MOKREW_CHECKLIST_SAVED,'native-network.json');
const policy={probes:[],requests:[]};
const report=()=>{
  const temporary=proof+'.'+process.pid+'.tmp';
  writeFileSync(temporary,JSON.stringify(policy,null,2));
  renameSync(temporary,proof);
};
for(const host of ['192.0.2.1','2001:db8::1']){
  // Documentation prefixes. The sandbox must refuse connect before any data.
  const result=await new Promise(resolve=>{
    const socket=connect({host,port:443});
    const finish=reason=>{socket.destroy();resolve(reason)};
    socket.setTimeout(900,()=>finish('timeout'));
    socket.once('connect',()=>finish('connected'));
    socket.once('error',error=>finish(error.code));
  });
  policy.probes.push({host,result});report();
  assert.equal(result,'EPERM');
}
for(const channel of ['http.client.request.start','undici:request:create']) {
  subscribe(channel,({request})=>{
    const target=request.origin ? new URL(request.origin).hostname : request.host;
    policy.requests.push({channel,host:target,at:Math.round(performance.now()-begin)});
    report();
  });
}
