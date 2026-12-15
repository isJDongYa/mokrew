import assert from 'node:assert/strict';

export async function checkDialogs(module,run){
  const {build}=await import('esbuild');
  const {mkdtempSync,rmSync,readFileSync,writeFileSync}=await import('node:fs');
  const {join}=await import('node:path');
  const {pathToFileURL}=await import('node:url');
  const {tmpdir}=await import('node:os');
  const {spawnSync}=await import('node:child_process');
  const bundle=await build({entryPoints:['dist/tree/node_modules/@mokrew/growth.web/dist/ui/'+module+'.js'],
    globalName:'tools',format:'iife',platform:'browser',bundle:true,write:false});
  const css=['workbench','panels'].map(k=>readFileSync('packages/growth.web/assets/'+k+'.css','utf8')).join('\n');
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
