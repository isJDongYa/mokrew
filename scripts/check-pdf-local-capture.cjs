// An isolated regression launcher. Never alter the macOS privacy database
// or ask for permission. The renderer still uses the normal app sandbox.
const {app,desktopCapturer,systemPreferences}=require('electron');
const {writeFileSync}=require('node:fs');
const {join}=require('node:path');
const result={desktopRequests:0};
const persist=()=>writeFileSync(join(process.env.MOKREW_CHECKLIST_SAVED,'capture-policy.json'),JSON.stringify(result,null,2));
app.on('ready',()=>{
  result.os=process.platform==='darwin'?systemPreferences.getMediaAccessStatus('screen'):'unknown';
  persist();
});
desktopCapturer.getSources=async()=>{
  result.desktopRequests++;
  persist();
  throw new Error('Screen access denied by the PDF regression launcher');
};
import(process.env.MOKREW_TEST_CAPTURE_ENTRY).catch(e=>{console.error(e);app.exit(1)});
