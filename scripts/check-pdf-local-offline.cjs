// Test-only. Deny non-loopback Node connections in the host and Electron main
// process. Electron retains its normal renderer sandbox and Chromium network
// stack, with an additional allowlist on every newly created session.
const {Socket,connect}=require('node:net');
const {existsSync,renameSync,writeFileSync}=require('node:fs');
const {join}=require('node:path');
const assert=require('node:assert/strict');
const electron=!!process.versions.electron;
const saved=process.env.MOKREW_CHECKLIST_SAVED;
const proof=join(saved,electron?'electron-network.json':'network.json');
if(electron && existsSync(proof))renameSync(proof,join(saved,'electron-network-before-'+process.pid+'.json'));
const report={process:electron?'desktop':'host',pid:process.pid,probes:[],requests:[],rejected:[],sessions:0};
const flush=()=>writeFileSync(proof,JSON.stringify(report,null,2));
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
    report.requests.push({via:'node',host});flush();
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
      (cancel?report.rejected:report.requests).push({via:'chromium',host:hostname});flush();
      next({cancel});
    });
  });
  import(process.env.MOKREW_TEST_CAPTURE_ENTRY).catch(e=>{console.error(e);app.exit(1)});
}
