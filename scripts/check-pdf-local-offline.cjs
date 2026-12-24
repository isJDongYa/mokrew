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
// Test-only. Deny non-loopback Node connections in the host and Electron main
// process. Electron retains its normal renderer sandbox and Chromium network
// stack, with an additional allowlist on every newly created session.
const {Socket,connect}=require('node:net');
const {existsSync,openSync,readFileSync,renameSync,writeFileSync}=require('node:fs');
const {join}=require('node:path');
const assert=require('node:assert/strict');
const electron=!!process.versions.electron;
const saved=process.env.MOKREW_CHECKLIST_SAVED;
const proof=join(saved,electron?'electron-network.json':'network.json');
if(electron && existsSync(proof))renameSync(proof,join(saved,'electron-network-before-'+process.pid+'.json'));
const report={process:electron?'desktop':'host',pid:process.pid,probes:[],requests:[],rejected:[],sessions:0};
// The test runner can stop Electron while a final loopback request is logged.
// Publish only complete reports so the last verified snapshot stays readable.
function publish(file, record){
  const pending=file+'.'+record.pid+'.tmp';
  writeFileSync(pending, JSON.stringify(record,null,2));
  renameSync(pending, file);
}

let timer;
function flush(){
  clearTimeout(timer);
  timer=undefined;
  publish(proof,report);
}

// Chromium starts hundreds of local requests when loading its editor. Append
// each one before allowing it, and group the more expensive snapshot rewrites.
const journal=(file,pid)=>file+'.'+pid+'.jsonl';
const stream=electron ? openSync(journal(proof,process.pid),'wx') : undefined;
function permitted(via,host){
  const request={via,host};
  report.requests.push(request);
  if(!electron)return flush();
  writeFileSync(stream,JSON.stringify(request)+'\n');
  timer??=setTimeout(flush,50).unref();
}
if(!electron)process.once('exit',()=>{
  // The host waits for Electron to exit. Recover the tail even after SIGKILL.
  const file=join(saved,'electron-network.json');
  if(!existsSync(file))return;
  const client=JSON.parse(readFileSync(file,'utf8'));
  const log=readFileSync(journal(file,client.pid),'utf8');
  const requests=log.trimEnd().split('\n').filter(Boolean).map(line=>JSON.parse(line));
  assert.deepEqual(requests.slice(0,client.requests.length),client.requests);
  assert.ok(requests.every(({host})=>allow(host)));
  publish(file,{...client,requests});
});

const allow=host=>['127.0.0.1','localhost','::1','[::1]'].includes(host);
const original=Socket.prototype.connect;
Socket.prototype.connect=function(...args){
  const [first,second]=Array.isArray(args[0])?args[0]:args;
  const options=typeof first==='object'?first:{port:first,host:typeof second==='string'?second:'localhost'};
  if(!options.path){
    const host=options.host??'localhost';
    if(!allow(host)){
      report.rejected.push({via:'node',host});flush();
      const error=new Error('Non-local connections disabled by PDF desktop test');
      error.code='ERR_OFFLINE';
      process.nextTick(()=>this.destroy(error));
      return this;
    }
    permitted('node',host);
  }
  return original.apply(this,args);
};
for(const host of ['192.0.2.1','2001:db8::1']){
  const socket=connect({host,port:443});
  socket.once('error',error=>{
    report.probes.push({host,result:error.code});flush();
    assert.equal(error.code,'ERR_OFFLINE');
  });
}
if(electron){
  const {app}=require('electron');
  app.on('session-created',session=>{
    report.sessions++;flush();
    session.webRequest.onBeforeRequest({urls:['<all_urls>']},({url},next)=>{
      const {hostname,protocol}=new URL(url);
      if(!['http:','https:','ws:','wss:','ftp:'].includes(protocol))return next({});
      const cancel=!allow(hostname);
      if(cancel){
        report.rejected.push({via:'chromium',host:hostname});
        flush();
      }else permitted('chromium',hostname);
      next({cancel});
    });
  });
  import(process.env.MOKREW_TEST_CAPTURE_ENTRY).catch(e=>{console.error(e);app.exit(1)});
}
