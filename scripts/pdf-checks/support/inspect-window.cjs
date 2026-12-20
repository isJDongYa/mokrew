const { app, BrowserWindow } = require('electron');
const { writeFileSync } = require('node:fs');
const { join } = require('node:path');
const { pathToFileURL } = require('node:url');

const [folder, width, height] = process.argv.slice(2);
const files = ['index.html', 'inspect.js'].map(name => pathToFileURL(join(folder,name)).href);
app.setPath('userData',folder);
app.dock?.hide();
app.whenReady().then(async () => {
  const view = new BrowserWindow({
    show: false, width: Number(width), height: Number(height),
    webPreferences: { autoplayPolicy: 'no-user-gesture-required', backgroundThrottling: false, sandbox: true },
  });
  const contents = view.webContents;
  contents.setAudioMuted(true);
  contents.setWindowOpenHandler(() => ({ action: 'deny' }));
  let remoteAttempts=0;
  contents.session.webRequest.onBeforeRequest(({url}, done) => {
    if(/^https?:/u.test(url)) remoteAttempts++;
    done({ cancel: !files.includes(url) && !/^(?:blob|data):/u.test(url) });
  });
  await view.loadURL(files[0]);
  const result = await contents.executeJavaScript('window.run()', true);
  if(remoteAttempts) throw new Error('Unexpected network requests in the document inspector: '+remoteAttempts);
  writeFileSync(join(folder,'observations.json'),JSON.stringify(result));
  app.exit(0);
}).catch(error => {
  console.error(error);
  app.exit(1);
});
