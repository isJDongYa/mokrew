// Optional Node --import for acceptance runners. Never installed in the app.
import fs from 'node:fs';
import fsp from 'node:fs/promises';
import {syncBuiltinESMExports} from 'node:module';
import {createHash} from 'node:crypto';
import {fileURLToPath} from 'node:url';
import {isAbsolute,join,relative,resolve,sep} from 'node:path';

const output=process.env.MOKREW_PDF_INPUT_RECORD;
if(output) {
  const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
  const {readFileSync:read,realpathSync:real,writeFileSync:write}=fs;
  const input=real(process.env.MOKREW_TEST1_DIR);
  const roots=[input,...(process.env.MOKREW_PDF_FIXTURE_COPY?[real(process.env.MOKREW_PDF_FIXTURE_COPY)]:[])];
  const tree=real(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
  const repo=real(fileURLToPath(new URL('..',import.meta.url)));
  const root=real(process.cwd());
  const inside=(base,file)=>{const p=relative(base,file);return !isAbsolute(p)&&p!=='..'&&!p.startsWith('..'+sep)};
  if(root!==repo || !inside(repo,tree) || !inside(repo,real(resolve(output,'..'))))
    throw Error('PDF evidence and tree must belong to this worktree');
  const build=read(join(tree,'tree-lock.sha256'),'utf8').trim();
  if(sha(read(join(tree,'tree-lock.json')))!==build || read('dist/tree/tree-lock.sha256','utf8').trim()!==build)
    throw Error('PDF runtime lock mismatch');
  const records=new Map();
  const manifest=read(join(process.env.MOKREW_PDF_CORPUS,'manifest.json'));
  const expected=new Map(JSON.parse(manifest).samples.map(s=>[s.id,s.sha256]));
  const receipt=process.env.MOKREW_PDF_BUILD_RECORD;
  let inputIndex;
  if(receipt && fs.existsSync(receipt)) {
    const frozen=JSON.parse(read(receipt));
    const path=join(receipt,'../../基线',frozen.inputs+'.json');
    if(fs.existsSync(path)){
      const index=read(path);
      if(sha(index)!==frozen.inputs)throw Error('Fixture inventory does not match the recorded build');
      inputIndex=frozen.inputs;
      for(const [name,digest] of Object.entries(JSON.parse(index).sha256)){
        const id=sha('__echoink_document_fixtures__/pdf/'+name);
        if(expected.has(id) && expected.get(id)!==digest)throw Error('Fixture index conflict');
        expected.set(id,digest);
      }
    }
  }
  const observe=(inputPath,action)=>{
    if(inputPath instanceof URL)inputPath=fileURLToPath(inputPath);
    if(typeof inputPath!=='string'||!inputPath.toLowerCase().endsWith('.pdf'))return;
    const file=resolve(inputPath);
    const base=roots.find(r=>inside(r,file));
    if(!base||!fs.existsSync(file))return;
    if(!inside(base,real(file)))throw Error('PDF fixture escapes input root');
    const path=relative(base,file).split(sep).join('/');
    const id=sha(path);
    if(!records.has(file)){
      const digest=sha(read(file));
      if(expected.get(id)!==digest)throw Error('Unregistered or changed PDF input '+id);
      records.set(file,{id,digest,copy:base!==input,actions:[]});
    }
    const record=records.get(file);
    if(!record.actions.includes(action))record.actions.push(action);
  };
  for(const [api,keys] of [[fs,['readFileSync','copyFileSync','readFile','copyFile','createReadStream']],
                           [fsp,['readFile','copyFile']]])for(const key of keys){
    const original=api[key];
    api[key]=function(path,...args){observe(path,key);return original.call(this,path,...args)};
  }
  syncBuiltinESMExports();
  process.on('exit',()=>{
    const changed=[];
    for(const [path,record] of records){
      try{if(sha(read(path))!==record.digest)changed.push(record.id)}
      catch{changed.push(record.id)}
    }
    const verified=!changed.length && read(join(tree,'tree-lock.sha256'),'utf8').trim()===build &&
      sha(read(join(tree,'tree-lock.json')))===build;
    write(output,JSON.stringify({build,manifest:sha(manifest),inputIndex,script:sha(read(process.argv[1])),verified,
      inputs:[...records.values()],changed},null,2)+'\n');
    if(!verified)process.exitCode=1;
  });
}
