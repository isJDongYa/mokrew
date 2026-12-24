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
import { sheetDialogStyles } from './xlsx-dialog-styles.mjs';
import assert from 'node:assert/strict';

export function publishedSheetModule(browser, module) {
  const owners = browser.filter(file => file.endsWith('/dist/' + module + '.js'));
  assert.equal(owners.length, 1, 'Expected exactly one published browser module for ' + module);
  return owners[0];
}

export async function publishedSheetBundle(root, entries) {
  const { build } = await import('esbuild');
  const { readFileSync } = await import('node:fs');
  const { join } = await import('node:path');
  const { browser } = JSON.parse(readFileSync(join(root, 'tree-lock.json'), 'utf8'));
  const contents = Object.entries(entries).map(([module, symbol]) =>
    'export { ' + symbol + ' } from ' + JSON.stringify('./' + publishedSheetModule(browser, module)) + ';').join('\n');
  const bundle = await build({ stdin: { contents, resolveDir: root },
    globalName: 'sheetControls', format: 'iife', platform: 'browser', bundle: true, write: false });
  return bundle.outputFiles[0].text;
}

export async function checkDialogs(module,run){
  const {build}=await import('esbuild');
  const {mkdtempSync,rmSync,readFileSync,writeFileSync}=await import('node:fs');
  const {join}=await import('node:path');
  const {pathToFileURL}=await import('node:url');
  const {tmpdir}=await import('node:os');
  const {spawnSync}=await import('node:child_process');
  const root=process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree';
  const {browser}=JSON.parse(readFileSync(join(root,'tree-lock.json'),'utf8'));
  const entry = publishedSheetModule(browser, 'ui/' + module);
  const bundle=await build({entryPoints:[join(root,entry)],
    globalName:'tools',format:'iife',platform:'browser',bundle:true,write:false});
  const css=await sheetDialogStyles();
  const folder=mkdtempSync(join(tmpdir(),'xlsx-sheet-dialog-'));
  try{
    const page=join(folder,'org.html');
    writeFileSync(page,'<!doctype html><meta charset="utf-8"><style>'+css+'</style><body><script>'+
      bundle.outputFiles[0].text+'</script><script>('+run.toString()+')()</script></body>');
    for(const width of [360,1200]){
      const result=spawnSync(process.env.XLSX_TEST_CHROME,[
        '--headless=new','--disable-extensions','--disable-background-networking','--disable-sync','--no-first-run',
        '--no-default-browser-check','--user-data-dir='+join(folder,'profile'),'--window-size='+width+',760',
        '--virtual-time-budget=1800','--dump-dom',pathToFileURL(page).href
      ],{encoding:'utf8',timeout:30000,maxBuffer:10_000_000});
      assert.equal(result.status,0,String(result.error??result.stderr));
      assert.match(result.stdout.slice(-500),/<body>UI_OK<\/body>/u);
    }
  }finally{rmSync(folder,{force:true,recursive:true,maxRetries:2})}
}
