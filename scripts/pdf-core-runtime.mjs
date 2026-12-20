import {copyFileSync,readFileSync,writeFileSync,mkdirSync,mkdtempSync,realpathSync,rmSync} from 'node:fs';
import {tmpdir} from 'node:os';
import {dirname,join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {createHash} from 'node:crypto';

const fixtures=resolve(process.argv[2]),out=resolve(process.argv[3]);
mkdirSync(out,{recursive:true});
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const load=(pkg,path)=>import(pathToFileURL(join(tree,'node_modules/@mokrew',pkg,'dist',path+'.js')));
const engine=path=>load('growth.document.pdf','engine/pdfRuntime/'+path);
const {parsePdfDocumentAst:parse,compilePdfDocumentAst:compile}=await engine('document/pdfDocumentAst');
const {readPdfAgentAst:read}=await engine('document/pdfAgentAst');
const sha=data=>createHash('sha256').update(data).digest('hex');
const sample=name=>readFileSync(join(fixtures,name));
const save=(name,value)=>writeFileSync(join(out,name+'.json'),JSON.stringify(value,null,2));
async function setup(fn) {
  const {RunningTree}=await load('tree','startup');
  const root=realpathSync(mkdtempSync(join(tmpdir(),'mokrew-policy-')));
  const project=join(root,'files');
  mkdirSync(project);
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR=join(root,'home');
  const runtime=new RunningTree(join(root,'state'));
  try {
    const {id:workspace}=await runtime.dispatch('workspace.add',{path:project,name:'PDF policy'});
    const send=(name,args)=>runtime.dispatch(name,{workspace,...args});
    const open=async name=>{
      const path=join(project,name);
      mkdirSync(dirname(path),{recursive:true});
      copyFileSync(join(fixtures,name),path);
      const {id}=await send('document.open',{path,editor:true});
      await send('document.mode',{id,edit:true});
      return {id,path};
    };
    const tool=async(name,input)=>{
      let result=await send('tool.invoke',{name,input});
      if (result.detailResource) result=JSON.parse(runtime.resources.bytes(result.detailResource));
      if (!result.ok) throw new Error(result.text);
      return JSON.parse(result.text);
    };
    const query=async(id,scope,options={})=>(await tool('document_read',{id,pdf:{scope,...options}})).content;
    return await fn({root,project,runtime,workspace,send,open,tool,query});
  } finally {
    await runtime.close();
    rmSync(root,{recursive:true,force:true});
  }
}

export { setup, out, sample, sha, save, engine, read, parse, compile };
